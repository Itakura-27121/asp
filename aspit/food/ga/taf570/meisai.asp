<%@ Language=VBScript %><% option explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		    : meisai.asp
'*  版数			: 002
'*  機能概要		: 検索結果画面表示・更新処理
'*  備考			:
'*  更新履歴　　	: 2005/04/04 Ver 001 版数を001とする  by 元野
'*                  : 2005/11/02 Rev 5.11.4 エンターキーでの入力項目の移動機能を追加 by 安倍
'*                  : 2008/08/26 Rev 8.8.26 業態単位での売上基本設定に対応 by 安倍
'************************************************************************
Response.Buffer = TRUE 
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=SELL_STYLESHEET%>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function CommandOK()
{
	parent.fraCommand.koushinimg.src="../images/koushin.gif";
	parent.fraCommand.koushinimg.disabled=false;
}
function CommandNo()
{
	parent.fraCommand.koushinimg.src="../images/koushin_disable.gif";
	parent.fraCommand.koushinimg.disabled=true;
}

function agSagakuDisp()
{
var xIndex;
var xValue;

	for(xIndex=0;xIndex<7;xIndex++){
		/* 合計 */
		cfFormatNumber(frmMeisai.elements["hidGokei"+xIndex]);
		idGokei[xIndex].innerText=frmMeisai.elements["hidGokei"+xIndex].value

		/* 売上予測 */
		cfFormatNumber(frmMeisai.elements["hidUriYosoku"+xIndex]);
		idUriYosoku[xIndex].innerText=frmMeisai.elements["hidUriYosoku"+xIndex].value;
	}

}

function afChangeDisp(xTexNm,xLCnt,xFildNm)
{	
	var v_Gokei;
	var v_Koumoku;
	
	if (frmMeisai.elements[xTexNm][xLCnt].value == ''){frmMeisai.elements[xTexNm][xLCnt].value = 0;}
	//cfFormatNumber(frmMeisai.elements[xTexNm][xLCnt],4,0,1,false);
	
	v_Koumoku=Number(cfChgStrToNum(frmMeisai.elements[xTexNm][xLCnt].value))
	v_Gokei=Number(cfChgStrToNum(frmMeisai.elements[xFildNm].value))-Number(cfChgStrToNum(frmMeisai.hidYobi.value))+v_Koumoku;
	frmMeisai.elements[xFildNm].value=v_Gokei;

	afChangeTankaDisp(xLCnt)
	agSagakuDisp();

}

function afChangeTankaDisp(xLCnt)
{
	var v_TankaGokei;
	var xIndex;
	
	v_TankaGokei=0;
	
	
	for(xIndex=0;xIndex<frmMeisai.hidTimeCnt.value;xIndex++){
		frmMeisai.elements["LandDTanka"+ frmMeisai.hidKbn[xIndex].value][xLCnt].value=Number(cfChgStrToNum(frmMeisai.elements["txtLandDTanka"+ frmMeisai.hidKbn[xIndex].value][xLCnt].value))
		cfFormatNumber(frmMeisai.elements["txtLandDTanka"+ frmMeisai.hidKbn[xIndex].value][xLCnt],4,0,1,false);
		v_TankaGokei=Number(v_TankaGokei)+Number(frmMeisai.elements["LandDTanka"+ frmMeisai.hidKbn[xIndex].value][xLCnt].value)*Number(frmMeisai.elements["Yosoku"+xIndex][xLCnt].value)
	}	
	frmMeisai.elements["hidUriYosoku"+xLCnt].value=v_TankaGokei;

	agSagakuDisp();
}

function afInputCheck()
{
	var iIdx;
	var jIdx;
	
	for(iIdx=0;iIdx<6;iIdx++){
		/*予測*/
		for(jIdx=0;jIdx<frmMeisai.hidTimeCnt.value;jIdx++){
			if (csFuncIsNumeric2(frmMeisai.elements["Yosoku"+ jIdx][iIdx],3,0)==false){return false;}
			if (frmMeisai.elements["Yosoku"+ jIdx][iIdx].value>999){alert("3桁以上の入力はできません");frmMeisai.elements["Yosoku"+ jIdx][iIdx].focus();return false;}
			if (csFuncToHankaku(frmMeisai.elements["Yosoku"+ jIdx][iIdx])==false){return false;}
			if (afPluschk(frmMeisai.elements["Yosoku"+ jIdx][iIdx])==false){return false;}
			if (csFuncIsNumeric2(frmMeisai.elements["Yosoku"+ jIdx][iIdx],3,0)==false){return false;}
		}

		/*売上予測*/
		for(jIdx=0;jIdx<2;jIdx++){
			if (cfFormatNumber(frmMeisai.elements["txtLandDTanka"+ jIdx][iIdx],4,0,1)==false){alert("正しい数値を入力してください");frmMeisai.elements["txtLandDTanka"+ jIdx][iIdx].focus();return false;}
			if (frmMeisai.elements["txtLandDTanka"+ jIdx][iIdx].value>9999){alert("4桁以上の入力はできません");frmMeisai.elements["LandDTanka"+ jIdx][iIdx].focus();return false;}
			if (csFuncToHankaku(frmMeisai.elements["txtLandDTanka"+ jIdx][iIdx])==false){return false;}
			if (afPluschk(frmMeisai.elements["txtLandDTanka"+ jIdx][iIdx])==false){return false;}
		}
	}
	
	return true;

}

function afPluschk(xObject)
{
	//マイナス入力チェック
	//メッセージ表示・セットフォーカス
	var xVal = xObject.value;
	if(xVal<0)
	{
		alert("0以上を入力して下さい");
		//ロックされていない場合のみセットフォーカス
		if(xObject.disabled == false){
			xObject.focus();
		}
		return false;
	}
}

// 予測入力項目移動
function afMoveYosoku(apRow, apCol, apCnt, apKeyCode)
{
	// エンターキーが押されたならば
	if(apKeyCode == 13) {
		// 縦方向に1つ下へ移動
		apRow = apRow + 1;

		if(apRow >= apCnt) {
			// 客単価入力項目へ
			frmMeisai.elements["txtLandDTanka0"][apCol].focus();
			frmMeisai.elements["txtLandDTanka0"][apCol].select();
		}
		else {
			// 次の行へ
			frmMeisai.elements["Yosoku"+apRow][apCol].focus();
			frmMeisai.elements["Yosoku"+apRow][apCol].select();
		}
	}
}

// 客単価予測入力項目移動
function afMoveKyakuYosoku(apRow, apCol, apKeyCode)
{
	var apFlg = 0;		// 列移動判定ﾌﾗｸﾞ (0: 列移動なし, 1: 列移動有り)

	// エンターキーが押されたならば
	if(apKeyCode == 13) {
		// 縦方向の範囲チェック
		if(apRow >= 1) {
			// この列の最下端まできているので隣の列の先頭へ移動
			apRow = 0;

			// 横方向の範囲チェック
			if(apCol >= 6) {
				// 右下端まできているので先頭に戻す
				apCol = 0;
			}
			else {
				apCol = apCol + 1;
			}

			// 列移動ﾌﾗｸﾞを立てる
			apFlg = 1;
		}
		else {
			// 縦方向に1つ下へ移動
			apRow = apRow + 1;
		}

		if(apFlg == 0) {
			// 次の行へ
			frmMeisai.elements["txtLandDTanka"+apRow][apCol].focus();
			frmMeisai.elements["txtLandDTanka"+apRow][apCol].select();
		}
		else {
			// 次の列の予測入力項目へ
			frmMeisai.elements["Yosoku"+apRow][apCol].focus();
			frmMeisai.elements["Yosoku"+apRow][apCol].select();
		}
	}
}

<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>

//-->
</script>

<%
Dim apintError
Dim aglngKigyoCd				'所属企業コード
Dim agintkbn 					'本部or店舗
Dim agstrDate					'対象日
Dim agstrSessionID
Dim agintTenpo				    '店舗ﾃﾞｰﾀ
Dim agstrSql

Dim agvalTblData()				'検索結果データ配列
Dim apvalTblCnt					'検索結果データ件数

Dim agvalNameData()				'検索結果データ配列
Dim apvalNameCnt				'検索結果データ件数

Dim agTimeCnt
Dim apWeekDate(6)
Dim apYearWhere(6)
Dim ap4WeekWhere(1,6)
Dim ap4WeekWhereCnt
Dim apMinus

Dim agUriYosoku(6)
Dim agGokei(6)		
Dim agLunch(6)
Dim agDinner(6)

Dim xLandDTanka(3,6)
Dim xTotalUriageFor4Week(1,6)
Dim xSysDate

const xTimeLunch="1700"

call cfFormatNumber
call asMain
call cfCloseDatabase	'接続解除


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 002 全面改訂         by 元野
'************************************************************************
	Dim apintIdx
	Dim xIdx
	Dim xStrDate
	Dim apintFhase
	Dim xZenNen	
	Dim xPeriod

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	apintFhase = request("hidPhase")

	aglngKigyoCd = session("wk_comcd")	'企業CD
	agintTenpo = request("selTenpo")	'店舗CD
	agstrDate = request("Taisyo_Year") & "/" & Request("Taisyo_Month") & "/" & request("Taisyo_Day")'売上日
	agTimeCnt = request("hidTimeCnt")	

	xSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	if not(cfConnectDatabase) then  'データベース接続
		call asDisplayMsg(99)		'接続エラー
		exit sub
	end if
	apMinus=0
	For apintIdx=0 To 6	
		xPeriod=""
		'基点日～7日
		apWeekDate(apintIdx) = format(dateadd("d",apintIdx,format(agstrDate,"yyyy/mm/dd")),"yyyy/mm/dd")
		xStrDate=apWeekDate(apintIdx)
		'前年同曜日
		apYearWhere(apintIdx)=afSetDate(xStrDate,-1)
		'基点日～4週間前
		ap4WeekWhereCnt=0
		For xIdx=0 To 3	
			' 1週間前の日付を取得
			xStrDate=format(dateadd("d",-7,format(xStrDate,"yyyy/mm/dd")),"yyyy/mm/dd")
			' 取得した日付が祭日でないならば
			if suRestGet(xStrDate)=False then
				if xIdx=0 then
				else
					ap4WeekWhere(0,apintIdx)= ap4WeekWhere(0,apintIdx) & xPeriod
				end if
				ap4WeekWhere(0,apintIdx)=ap4WeekWhere(0,apintIdx) & "'" & xStrDate & "'"
				ap4WeekWhere(1,apintIdx)=ap4WeekWhere(1,apintIdx)+1
				xPeriod=","
			end if
		Next
	Next

	if apintFhase = 0 then				
	'----検索ボタン押下時----	
		
		if Not(Kensaku) then exit sub
		call SetHTML
	else								
	'----更新ボタン押下時----
						
		objConn.BeginTrans				'ﾄﾗﾝｻﾞｸｼｮﾝ

		if not(FncKoushin) then exit sub	
		
		objConn.CommitTrans				'ｺﾐｯﾄ
		
		call asMessageHTML(1)
	end if
	
end sub

function Kensaku
'************************************************************************
'*  関数名　　: function Kensaku() 
'*  版数　　　: 001
'*  機能概要　: 検索＆格納処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 新規作成         by 元野
'*            : 2005/11/04 Rev 5.11.4 客単価4週平均表示に対応 by 安倍
'*            : 2008/08/26 Rev 8.8.26 業態単位の売上基本設定に対応 by 安倍
'************************************************************************
	Dim xIntIdx
	Dim xIdx
	Dim apStrTable()				
	Dim apStrTableCnt					
	Dim xLoop
	Dim xFlg
	Dim xSelect
	Dim xFrom
	Dim xWhere
	Dim xOutKbn
		
	Kensaku=false
	
	xFlg=0
	
	' 業態単位での設定があるかを調べる
	agstrSql = " select " 
	For xIntIdx = 0 To 47
		agstrSql = agstrSql & "出力順" & xIntIdx
		If xIntIdx <> 47 Then
			agstrSql = agstrSql & ", "
		End If
	Next
	agstrSql = agstrSql & ", 出力時間区分 "
	agstrSql = agstrSql & " from M_売上業態基本 where 企業CD = " & aglngKigyoCd
	agstrSql = agstrSql & " and 業態CD in ( "
	agstrSql = agstrSql & " select 業態CD from M_店舗 where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpo & ") "

	Select Case cfMkArraySearchData(agstrSql, apStrTableCnt, apStrTable, false)
		Case SQL_DATA_NONE
			' 業態単位での設定がないので企業全体の設定を確認
			agstrSql = " SELECT "
			For xIntIdx=0 To 47
				agstrSql = agstrSql & "出力順" & xIntIdx
				If xIntIdx<>47 Then
					agstrSql = agstrSql & ","
				End If	
			Next
			agstrSql = agstrSql & ",出力時間区分"
			agstrSql = agstrSql & "  FROM M_売上基本"
			agstrSql = agstrSql & " WHERE 企業CD=" & aglngKigyoCd 

			'検索データの取得
			select case cfMkArraySearchData(agstrSql,apStrTableCnt,apStrTable,false)
				case SQL_DATA_NONE
					asMessageHTML(4)
					exit function
				case SQL_SUCCESS
					agTimeCnt=0
					For xIntIdx=0 To 47
						If apStrTable(xIntIdx,0)="1"then
							For xIdx=0 To 47
								If apStrTable(xIntIdx,0)<>"0"then
									Redim Preserve agvalTblData(21,agTimeCnt)
									agvalTblData(0,agTimeCnt)=TimeGet(xIntIdx)
									agTimeCnt=agTimeCnt+1
								end if	
								xIntIdx=xIntIdx+1
								if xIntIdx>47 then
									xIntIdx=0
									xFlg=1
								end if
							Next
						End if
						if xFlg=1 Then
							exit for
						end if
					Next
				Case Else
					'エラー
					asMessageHTML(SQL_NG)
					exit function
			end select	
		Case SQL_SUCCESS
			agTimeCnt=0
			For xIntIdx=0 To 47
				If apStrTable(xIntIdx,0)="1"then
					For xIdx=0 To 47
						If apStrTable(xIntIdx,0)<>"0"then
							Redim Preserve agvalTblData(21,agTimeCnt)
							agvalTblData(0,agTimeCnt)=TimeGet(xIntIdx)
							agTimeCnt=agTimeCnt+1
						end if	
						xIntIdx=xIntIdx+1
						if xIntIdx>47 then
							xIntIdx=0
							xFlg=1
						end if
					Next
				End if
				if xFlg=1 Then
					exit for
				end if
			Next
		Case Else
			'エラー
			asMessageHTML(SQL_NG)
			exit function
	End Select
	
	if apStrTable(48,0)="1" then
		xOutKbn="O"
	else
		xOutKbn="S"
	end if
	
	xSelect=" (SELECT " & xOutKbn & "客数"
	xFrom  =" FROM A_日別時間売上F"

	xFlg=0
	
	For xLoop =0 To agTimeCnt-1
	
		xWhere =" WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & agintTenpo
		xWhere=xWhere & " AND 時間=" & Cint(left(agvalTblData(0,xLoop),2))
		xWhere=xWhere & " AND 分=" & Cint(right(agvalTblData(0,xLoop),2))

		For xIntIdx=0 to 6
			'SQL文作成(A_日別時間売上予測F)
			agstrSql = " select 店舗CD,"
			agstrSql = agstrSql & xSelect & xFrom & xWhere & " AND 売上日 ='" & apYearWhere(xIntIdx) & "') 前年,"
			agstrSql = agstrSql & " (SELECT Round(Sum(" & xOutKbn & "客数/" & ap4WeekWhere(1,xIntIdx) & "), 0) " & xFrom & xWhere
			agstrSql = agstrSql & "     AND 売上日 IN(" & ap4WeekWhere(0,xIntIdx) & ")) Four週,"
			agstrSql = agstrSql & " (SELECT 客数 FROM A_日別時間売上予測F" & xWhere & " AND 売上日 ='" & apWeekDate(xIntIdx) & "') 予測"
			agstrSql = agstrSql & " From M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & agintTenpo

			'検索データの取得
			select case cfMkArraySearchData(agstrSql,apStrTableCnt,apStrTable,false)
			case SQL_NG	'エラー
				asMessageHTML(SQL_NG)
				exit function
			case SQL_DATA_NONE
				agvalTblData((xIntIdx*3)+1,xLoop)="0"		' 前年実績客数
				agvalTblData((xIntIdx*3)+2,xLoop)="0"		' 4週平均実績客数
				agvalTblData((xIntIdx*3)+3,xLoop)=null		' 予測客数
			case else
				agvalTblData((xIntIdx*3)+1,xLoop)=cfSetZero(apStrTable(1,0))	' 前年実績客数
				agvalTblData((xIntIdx*3)+2,xLoop)=cfSetZero(apStrTable(2,0))	' 4週平均実績客数
				agvalTblData((xIntIdx*3)+3,xLoop)=cfSetZero(apStrTable(3,0))	' 予測客数
			end select
			
			if	xFlg=0 Then
				'客単価取得(ランチ単価)
				if suTankaGet(0,xLandDTanka(0,xIntIdx),apWeekDate(xIntIdx))=false then exit function
				'客単価取得(ディナー単価)
				if suTankaGet(1,xLandDTanka(1,xIntIdx),apWeekDate(xIntIdx))=false then exit function
				' 4週平均客単価実績取得(ランチ単価)
				If suTankaGetFrom4WeekAvg(0, xLandDTanka(2, xIntIdx), xOutKbn, xIntIdx) = False Then Exit Function
				' 4週平均客単価実績取得(ディナー単価)
				If suTankaGetFrom4WeekAvg(1, xLandDTanka(3, xIntIdx), xOutKbn, xIntIdx) = False Then Exit Function
			end if	
		Next
		xFlg=1
	Next
	

	Kensaku = true
	
end function

function TimeGet(xIdx)
'************************************************************************
'*  関数名　　: TimeGet() 
'*  版数　　　: 001
'*  機能概要　: 時間帯の取得
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/05 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim xhh
	
	xhh=int(xIdx/2)
	
	if len(xhh)<>2 then
		xhh="0" & xhh
	end if
		
	xStr=xIdx mod 2

	if xStr<>0 then
		TimeGet=xhh & ":30"
	else
		TimeGet=xhh & ":00"
	end if

end function

function afSetDate(pDate,pSpanYear)
'************************************************************************
'*  関数名　　: TimeGet() 
'*  版数　　　: 001
'*  機能概要　: 前年同曜日の日付取得
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/05 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim xDate
Dim xDiff

	xDate=Dateadd("yyyy",pSpanYear,pDate)
	xDiff=WeekDay(xDate)-WeekDay(pDate)
	if Abs(xDiff)<4 then
		xDate=Format(DateAdd("d",-xDiff,xDate),"yyyy/mm/dd")
	else
		xDate=Format(DateAdd("d",7-xDiff,xDate),"yyyy/mm/dd")
	end if

	afSetDate=xDate
	
end function

function FncKoushin()
'************************************************************************
'*  関数名　　: FncKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新/追加
'*  引数　　　: 無し
'*  戻り値　　: False:エラー True:正常
'*  備考　　　:
'*  更新履歴　: 2005/04/08 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim xSql
Dim apintIdx
Dim apLoopIdx
Dim apKyakuSuCnt
Dim xTime
Dim xKyakuSu
Dim xKyakuTanka(1)

	FncKoushin = false
	

	'DELETE(A_日別時間売上予測F)
	xSql = " DELETE FROM A_日別時間売上予測F"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & " AND 店舗CD=" & agintTenpo
	xSql = xSql & " AND 売上日 IN("
	For apintIdx=0 To 6
		xSql = xSql & " '" & apWeekDate(apintIdx) & "'"
		IF apintIdx<>6 Then
			xSql = xSql & ","
		Else
			xSql = xSql & ")"
		End If
	Next
	
	objConn.execute xSql
	
	if err<>0 then
		objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		call asMessageHTML(SQL_NG)
		exit function
	end if
	
	xKyakuTanka(0) = Split(Request("LandDTanka0"),",")
	xKyakuTanka(1) = Split(Request("LandDTanka1"),",")
	xTime = Split(Request("hidTime"),",")
	apKyakuSuCnt=0
	For apLoopIdx=0 To agTimeCnt-1
		xKyakuSu = Split(Request("Yosoku" & apLoopIdx & ""),",")
		For apintIdx=0 To 6
			'INSERT(A_日別時間売上予測F)
			xSql = " INSERT INTO A_日別時間売上予測F"
			xSql = xSql & " (企業CD,"
			xSql = xSql & " 店舗CD,"
			xSql = xSql & " 売上日,"
			xSql = xSql & " 時間,"
			xSql = xSql & " 分,"
			xSql = xSql & " 客数,"
			xSql = xSql & " 金額,"
			xSql = xSql & " 客単価,"
			xSql = xSql & " ﾕｰｻﾞID,更新日付)" 
			xSql = xSql & " VALUES ("
			xSql = xSql & aglngKigyoCd & ","
			xSql = xSql & agintTenpo & ","
			xSql = xSql & "'" & apWeekDate(apintIdx) & "',"
			xSql = xSql & left(Trim(xTime(apLoopIdx)),2) & ","
			xSql = xSql & Right(Trim(xTime(apLoopIdx)),2) & ","
			xSql = xSql & Trim(xKyakuSu(apintIdx)) & ","
			If left(Trim(xTime(apLoopIdx)),2) & Right(Trim(xTime(apLoopIdx)),2) < xTimeLunch then
				xSql = xSql & Ccur(Trim(xKyakuSu(apintIdx))) * Ccur(Trim(xKyakuTanka(0)(apintIdx))) & ","
				xSql = xSql & Trim(xKyakuTanka(0)(apintIdx)) & ","
			Else
				xSql = xSql & Ccur(Trim(xKyakuSu(apintIdx))) * Ccur(Trim(xKyakuTanka(1)(apintIdx))) & ","
				xSql = xSql & Trim(xKyakuTanka(1)(apintIdx)) & ","
			End if
			xSql = xSql & "'" & Session("LogonID") & "'"
			xSql = xSql & ",'" & xSysDate & "')"
							
			objConn.execute xSql
	
			if err<>0 then
				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				call asMessageHTML(SQL_NG)
				exit function
			end if
		Next
	Next
	
	'A_日別売上予測F
	if not(Fnc_UriYosoku) then exit function	

	FncKoushin = true

end function

function Fnc_UriYosoku()
'************************************************************************
'*  関数名　　: Fnc_UriYosoku() 
'*  版数　　　: 001
'*  機能概要　: A_日別売上予測FへUpdate
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/05 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim xSql
Dim apintIdx
Dim apStrTemp()				
Dim apStrTempCnt
Dim xKyakuSu
Dim xKingaku				

	Fnc_UriYosoku=false

	For apintIdx=0 To 6

		xKyakuSu = Replace(Request("hidGokei" & apintIdx),",","")
		xKingaku = Replace(Request("hidUriYosoku" & apintIdx),",","")
		
		'SELECT(A_日別売上予測F)
		xSql = " SELECT 企業CD FROM A_日別売上予測F"
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & " AND 店舗CD=" & agintTenpo
		xSql = xSql & " AND 売上日='" & apWeekDate(apintIdx) & "'"
		
		select case cfMkArraySearchData(xSql,apStrTempCnt,apStrTemp,false)
		case SQL_NG			'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			asMessageHTML(SQL_NG)
			exit function
		case SQL_DATA_NONE	'Insert
			'INSERT(A_日別時間売上予測F)
			xSql = " INSERT INTO A_日別売上予測F"
			xSql = xSql & " (企業CD,"
			xSql = xSql & " 店舗CD,"
			xSql = xSql & " 売上日,"
			xSql = xSql & " 客数,"
			xSql = xSql & " 金額,"
			xSql = xSql & " ﾕｰｻﾞID,更新日付)" 
			xSql = xSql & " VALUES ("
			xSql = xSql & aglngKigyoCd & ","
			xSql = xSql & agintTenpo & ","
			xSql = xSql & "'" & apWeekDate(apintIdx) & "',"
			xSql = xSql & xKyakuSu & ","
			xSql = xSql & xKingaku & ","
			xSql = xSql & "'" & Session("LogonID") & "'"
			xSql = xSql & ",'" & xSysDate & "')"
		case SQL_SUCCESS	'Update
			xSql = " UPDATE A_日別売上予測F SET"
			xSql = xSql & " 客数=" & xKyakuSu
			xSql = xSql & ",金額=" & xKingaku 
			xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
			xSql = xSql & ",更新日付='" & xSysDate & "'"
			xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
			xSql = xSql & "   AND 店舗CD=" & agintTenpo
			xSql = xSql & "   AND 売上日='" & apWeekDate(apintIdx) & "'"
		end select

		objConn.execute xSql
	
		if err<>0 then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			call asMessageHTML(SQL_NG)
			exit function
		end if
		
	Next

	Fnc_UriYosoku=true
	
end function

function SetHTML
'************************************************************************
'*  関数名　　: function SetHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成(検索結果)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 版数を001とする  by 元野
'*            : 2005/11/02 Rev 5.11.4 エンターキーでの入力項目移動機能を追加 by 安倍
'************************************************************************
	Dim xIdx
	Dim xIdx2
	
%>
<body onload="CommandOK();agSagakuDisp();">
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp?hidPhase=1&amp;hidstart=<%=request("hidstart")%>&amp;nextjyoken=<%=request("nextjyoken")%>">
	<table ALIGN="center" VALIGN="top" WIDTH="993px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
		<tr height="16px" ALIGN="center">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap colspan="22"><font color="white">客数予測</font></td>
		</tr>
		<tr height="16px" ALIGN="center">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="9%" nowrap rowspan="2"><font color="white">時間帯</font></td>
<%		For xIdx=0 To 6		%>		
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="13%" nowrap colspan="3"><font color="white"><%=apWeekDate(xIdx)%>&nbsp;<%=afGet_WeekDay(apWeekDate(xIdx))%></font></td>
<%		Next				%>		
		</tr>
		<tr height="16px" ALIGN="center">
<%		For xIdx=1 To 7		%>		
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="3%" nowrap><font color="white">前年</font></td>
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="3%" nowrap><font color="white">４週</font></td>
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="7%" nowrap><font color="white">予測</font></td>
<%		Next				%>		
		</tr>
<%		For xIdx=0 To agTimeCnt		%>		
		<tr height="20px" ALIGN="center">
<%			If xIdx=agTimeCnt Then%>
				<td bgcolor="<%=SELL_TABLE_TITLE%>" width="9%" nowrap><font color="white">合計</font></td>
<%			Else%>			
				<td bgcolor="<%=SELL_TABLE_TITLE%>" width="9%" nowrap><font color="white"><%=agvalTblData(0,xIdx)%></font>
				<input type="hidden" name="hidTime" value="<% = agvalTblData(0,xIdx) %>">
<%				if agvalTblData(0,xIdx) < Left(xTimeLunch,2) & ":" & Right(xTimeLunch,2) Then%>
					<input type="hidden" name="hidKbn" value="0"></td>
<%				Else%>
					<input type="hidden" name="hidKbn" value="1"></td>
<%				End If
			End If
			For xIdx2=0 To 6		
				If xIdx=agTimeCnt Then%>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="28px" nowrap>&nbsp;</td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="28px" nowrap>&nbsp;</td>
					<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
						<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
							<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
								<label id="idGokei"></label></td>
							<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>名</td>
						</table>
					</td>
<%				Else%>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="28px" nowrap><%=agvalTblData((xIdx2*3)+1,xIdx)%></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="28px" nowrap><%=agvalTblData((xIdx2*3)+2,xIdx)%></td>
					<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
						<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
							<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
								<input type="text" name="Yosoku<%=xIdx%>" style="text-align:right;width:100%" maxlength="3"
								    value="<%=agvalTblData((xIdx2*3)+3,xIdx)%>"
									onfocus="frmMeisai.hidYobi.value=this.value;"
									onchange="afChangeDisp('Yosoku<%=xIdx%>','<%=xIdx2%>','hidGokei<%=xIdx2%>');"
									onKeyDown="afMoveYosoku(<%=xIdx%>, <%=xIdx2%>, <%=agTimeCnt%>, window.event.keyCode);">
							<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>名</td>
						</table>
<%						if agvalTblData(0,xIdx) < Left(xTimeLunch,2) & ":" & Right(xTimeLunch,2) Then
							agLunch(xIdx2)=agLunch(xIdx2)+Ccur(cfSetZero(agvalTblData((xIdx2*3)+3,xIdx)))
						Else
							agDinner(xIdx2)=agDinner(xIdx2)+Ccur(cfSetZero(agvalTblData((xIdx2*3)+3,xIdx)))
						End If
						agGokei(xIdx2)=agLunch(xIdx2)+agDinner(xIdx2)%>
					</td>
<%				End If
			Next				%>		
		</tr>
<%		Next				%>		
	</table>

	<table><tr height="1px"><td height="1px"></td></tr></table>

<%	Dim xName(2)
	Dim xTankaLoop
	
		xName(0)="ランチ"
		xName(1)="ディナー"
		xName(2)="売上予測"
%>
	<table ALIGN="center" VALIGN="top" WIDTH="993px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
		<tr height="16px" ALIGN="center">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="100%" nowrap colspan="15">
				<font color="white">客単価予測(前４週実績 / 予測)</font></td>
		</tr>
		<tr height="16px" ALIGN="center">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="9%" nowrap><font color="white">&nbsp;</font></td>
<%	For xIdx = 0 To 13 %>
<%		If (xIdx Mod 2) = 0 Then %>
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="6%" nowrap><font color="white">実績</font></td>
<%		Else %>
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="6%" nowrap><font color="white">予測</font></td>
<%		End If %>
<%	Next %>
		</tr>
<%	For xTankaLoop=0 To 2	%>
		<tr height="20px" ALIGN="center">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="9%" nowrap><font color="white"><%=xName(xTankaLoop)%></font></td>
<%		For xIdx=0 To 6		%>		
			<!-- 客単価４週前平均額を表示 -->
<%			If xTankaLoop = 2 Then %>
				<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="6%" nowrap>
					<%= FormatNumber(CCur(xTotalUriageFor4Week(0, xIdx)) + CCur(xTotalUriageFor4Week(1, xIdx)), 0) %>
				</td>
<%			Else %>
				<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="6%" nowrap><%= FormatNumber(xLandDTanka(xTankaLoop + 2, xIdx),0) %></td>
<%			End If %>
<%			If xTankaLoop=2 Then%>
				<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap width="7%">
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
						<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
							<label id="idUriYosoku"></label></td>
						<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>円</td>
					</table>
				</td>
<%			Else		%>				
				<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap width="7%">
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
						<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
							<input type="text" name="txtLandDTanka<%=xTankaLoop%>" style="text-align:right;width:100%" maxlength="5"
							    value="<%=FormatNumber(xLandDTanka(xTankaLoop,xIdx),0)%>"
							    onchange="afChangeTankaDisp('<%=xIdx%>');"
								onKeyDown="afMoveKyakuYosoku(<%=xTankaLoop%>, <%=xIdx%>, window.event.keyCode);">
							<input type="hidden" name="LandDTanka<%=xTankaLoop%>" value="<%=xLandDTanka(xTankaLoop,xIdx)%>">
						<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>円</td>
					</table>
				</td>
<%				agUriYosoku(xIdx)=(Ccur(agLunch(xIdx))*Ccur(xLandDTanka(0,xIdx)))+(Ccur(agDinner(xIdx))*Ccur(xLandDTanka(1,xIdx)))
			End If
		Next				%>		
		</tr>
<%	Next	%>
	</table>		
		<input type="hidden" name="hidYobi">
		<input type="hidden" name="hidTimeCnt" value="<% = agTimeCnt %>">
		<input type="hidden" name="selTenpo" value="<% = agintTenpo %>">
		<input type="hidden" name="Taisyo_Year" value="<% = request("Taisyo_Year") %>">
		<input type="hidden" name="Taisyo_Month" value="<% = Request("Taisyo_Month") %>">
		<input type="hidden" name="Taisyo_Day" value="<% = request("Taisyo_Day") %>">
		<%'For xIdx=0 To agTimeCnt-1%>
			<!--<input type="hidden" name="hidTime" value="<%' = agvalTblData(0,xIdx) %>">-->
		<%'Next%>
		<%For xIdx=0 To 6%>
			<input type="hidden" name="hidGokei<%=xIdx%>" value="<%=agGokei(xIdx)%>">
			<input type="hidden" name="hidUriYosoku<%=xIdx%>" value="<%=agUriYosoku(xIdx)%>">
		<%Next%>
	</form>
</body>
</html>
<%	
	SetHTML = SQL_SUCCESS
end function


sub asMessageHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: MsgCd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/14 Ver 001 版数を001とする  by moto
'*  　　　　　: 2005/02/03 Ver 002 全面改訂         by 元野
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 0
			apstrMsg = "新規登録が正常に完了しました"
		case 1
			apstrMsg = "更新登録が正常に完了しました"
		case SQL_NG
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		case 4
			apstrMsg = "売上基本マスタが設定されていません"
		case 6
			apstrMsg = "入力データはありません"
	end select
	'HTML作成
	
	%>	
	<body onload="CommandNo();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</html>
<%
end sub
%>

<%
Function afGet_WeekDay(apstrDay)
'************************************************************************
'*  関数名　　: Function afGet_WeekDay() 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
	
	select case WeekDay(apstrDay)
	case 1
		afGet_WeekDay = "(日)"
	case 2
		afGet_WeekDay = "(月)"
	case 3
		afGet_WeekDay = "(火)"
	case 4
		afGet_WeekDay = "(水)"
	case 5
		afGet_WeekDay = "(木)"
	case 6
		afGet_WeekDay = "(金)"
	case 7
		afGet_WeekDay = "(土)"
	end select		

end function
%>

<%
Function suRestGet(xThisDate)
'************************************************************************
'*  関数名　　: Function suRestGet(xThisDate) 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim xSql 
	Dim agRestData()				'祝祭日データ
	Dim agRestCnt					'祝祭日データ総数
 
	suRestGet=False

    xSql = "Select 年月日 From M_祝祭日"
    xSql = xSql & " Where 年月日='" & xThisDate & "'"
         
	'検索データの取得
	select case cfMkArraySearchData(xSql,agRestCnt,agRestData,false)
	case SQL_DATA_NONE
		exit Function
	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit Function
	end select	
	apMinus=apMinus+1
	suRestGet=true
	
End Function
%>

<%
Function suTankaGet(xKbn,vTanka,xStrUriDate)
'************************************************************************
'*  関数名　　: Function suTankaGet(xKbn) 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim xSql 
	Dim agTankaData()				
	Dim agTankaCnt				
 
	suTankaGet=False

	    xSql = "Select Distinct 客単価 From A_日別時間売上予測F"
	    xSql = xSql & " Where 企業CD=" & aglngKigyoCd 
	    xSql = xSql & "   And 店舗CD=" & agintTenpo
	    xSql = xSql & "   And 売上日='" & xStrUriDate & "'"
		IF xKbn = 0 Then
			xSql = xSql & " And Right('0'+convert(varchar,時間),2)+ Right('0'+convert(varchar,分),2)<" & xTimeLunch 
		Else
			xSql = xSql & " And Right('0'+convert(varchar,時間),2)+ Right('0'+convert(varchar,分),2)>=" & xTimeLunch 
		End If
		
	'検索データの取得
	select case cfMkArraySearchData(xSql,agTankaCnt,agTankaData,false)
	case SQL_DATA_NONE
		vTanka=0
	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit Function
	case SQL_SUCCESS
		vTanka=cfSetZero(agTankaData(0,0))
	end select	
	
	suTankaGet=true
	
End Function

Function suTankaGetFrom4WeekAvg(xKbn,vTanka,xOutKbn,xIntIdx)
'************************************************************************
'*  関数名　　: Function suTankaGetFrom4WeekAvg(xKbn) 
'*  版数　　　: 001
'*  機能概要　: 対象売上日の同曜日4週間前分の平均客単価を計算して取得
'*  引数　　　: xKbn		0: ランチ, 1: ディナー
'*            : xTanka		計算単価受取バッファ
'*            : xOutKbn		O: , S:
'*            : xIntIdx
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/11/04 Rev 5.11.4 新規作成 by 安倍
'************************************************************************
	Dim xSql 
	Dim agTankaData()				
	Dim agTankaCnt				
 
	suTankaGetFrom4WeekAvg = False

	xSql = "SELECT "
	xSql = xSql & " CASE WHEN SUM(" & xOutKbn & "客数) > 0 THEN "
	xSql = xSql & " ROUND(((SUM(" & xOutKbn & "金額) / SUM(" & xOutKbn & "客数))), 0) ELSE 0 END "
	xSql = xSql & ", CASE WHEN SUM(" & xOutKbn & "客数) > 0 THEN "
	xSql = xSql & " ROUND(SUM(" & xOutKbn & "金額) / " & ap4WeekWhere(1, xIntIdx) & ", 0) ELSE 0 END "
	xSql = xSql & " FROM A_日別時間売上F"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & " AND 店舗CD = " & agintTenpo
	xSql = xSql & " AND 売上日 IN(" & ap4WeekWhere(0, xIntIdx) & ") "

	IF xKbn = 0 Then
		' ランチ分の計算が指定されている場合
		xSql = xSql & " AND RIGHT('0'+CONVERT(VARCHAR,時間),2)+ RIGHT('0'+CONVERT(VARCHAR,分),2)<" & xTimeLunch 
	Else
		' ディナー分の計算が指定されている場合
		xSql = xSql & " AND RIGHT('0'+CONVERT(VARCHAR,時間),2)+ RIGHT('0'+CONVERT(VARCHAR,分),2)>=" & xTimeLunch 
	End If

	'検索データの取得
	select case cfMkArraySearchData(xSql,agTankaCnt,agTankaData,false)
	case SQL_DATA_NONE
		vTanka=0
		xTotalUriageFor4Week(xKbn, xIntIdx) = 0
	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit Function
	case SQL_SUCCESS
		vTanka=cfSetZero(agTankaData(0,0))
		xTotalUriageFor4Week(xKbn, xIntIdx) = cfSetZero(agTankaData(1,0))
	end select	
	
	suTankaGetFrom4WeekAvg = True

End Function
%>
