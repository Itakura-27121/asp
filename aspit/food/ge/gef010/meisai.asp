<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=GE_STYLESHEET%>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//-->
</script>

</head>

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2001/10/04 Ver 001 版数を001とする  by 高松
'************************************************************************
	dim agvalDataTbl()		'データ保存配列
	dim agvalTimeTbl()		'データ保存配列
	dim agvalDataCnt		'検索結果データ件数
	dim agvalTimeCnt		'検索結果データ件数
	dim agvalTimeKbn        '分析時間単位
	dim agcurSumUriGak      '合計売上金額
	dim agcurSumUriSu       '合計売上客数
	dim agPhase				'フェイズフラグ
	Dim aglngKigyoCd		'企業CD
	
	'メイン
	call asMain

sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber

	aglngKigyoCd = Session("wk_ComCD")
	select case Request("hidPhase")
	case "1","2"
	'初期表示
		'画面表示
		select case afGetShiftTime
		case SQL_SUCCESS
		'更新画面表示
			select case afDataGet
			case SQL_SUCCESS, SQL_DATA_NONE
				call asHTML
			case SQL_NG
			'エラー
			end select
		case SQL_DATA_NONE
		'新規画面表示
			call asDisplayMsg(4)
		case SQL_NG
		'エラー
		end select
	case else
	'新規登録
		if afDataTouroku = true then
			call asDisplayMsg(2)
		end if
	end select

End sub

%>
<%
Function afDataGet()
'************************************************************************
'*  関数名　　: afDataGet() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（E_ｼﾌﾄ売上割合F・E_WK_ｼﾌﾄ売上割合F）
'*  引数　　　: apintFileCd:ﾌｧｲﾙ呼び出しCD
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
	dim apintDataCnt    'ｼﾌﾄ売上割合件数
	dim apintTimeCnt    'ｼﾌﾄ時間帯件数
	Dim apintResultFlg
	Dim xTempArray()
	Dim xTemp
	Dim apstrStartTime
	Dim apstrEndTime

on error resume next
	
	'--*---*---ワークテーブルの作成--*---*---
	if Request("hidPhase") = "2" then
	
		xStr = "SELECT 開始時間,終了時間 FROM M_ｼﾌﾄ基本 WHERE 企業CD = " & aglngKigyoCd
		apintResultFlg = cfMkArraySearchData(xStr,xTemp,xTempArray,true)		
		select case apintResultFlg
		case SQL_SUCCESS
			apstrStartTime = Replace(xTempArray(0,0),":","")
			apstrEndTime =  Replace(xTempArray(1,0),":","")
		case SQL_DATA_NONE
			call asDisplayMsg(4)
			exit function
		case SQL_NG
			call asDisplayMsg(99)
			exit function
		end select
		
		'データベース接続
		call cfConnectDatabase
		'ﾄﾗﾝｻﾞｸｼｮﾝ
		objConn.BeginTrans		

		'SQL文作成
		xStr = "PE_曜日別平均売上計算 " & aglngKigyoCd & "," & cint(Request("selTenpo"))
		'xStr = "DELETE FROM E_ｼﾌﾄ売上割合F WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & cint(Request("selTenpo"))
		objConn.EXECUTE xStr
		if err<>0 then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans	
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99)
			'データベース接続解除
			call cfCloseDatabase
			afDataGet = SQL_DATA_NONE
			exit function
		end if

		'SQL文作成
		xStr = "PE_曜日時間別平均売上計算 " & aglngKigyoCd & "," & cint(Request("selTenpo")) & ",'" & Session("LogonID") & "'"
		objConn.EXECUTE xStr
		if err<>0 then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans	
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99)
			'データベース接続解除
			call cfCloseDatabase
			afDataGet = SQL_DATA_NONE
			exit function
		else
			call asDisplayMsg(3)
			'ｺﾐｯﾄ
			objConn.CommitTrans		
	
			'データベース接続解除
			call cfCloseDatabase
			afDataGet = SQL_NG
			exit function
		end if
		
'		xStr = "INSERT INTO E_ｼﾌﾄ売上割合F (" 
'		xStr = xStr & "企業CD,店舗CD,曜日,時間,分,"
'		xStr = xStr & "S平均売上金額,S金額構成比,S平均売上客数,S客数構成比,"
'		xStr = xStr & "O平均売上金額,O金額構成比,O平均売上客数,O客数構成比,"
'		xStr = xStr & "ﾕｰｻﾞID,更新日付"
'		xStr = xStr & ") SELECT "
'		xStr = xStr & "企業CD,店舗CD,曜日,時間,分,"
'		xStr = xStr & "S平均売上金額,S金額構成比,S平均売上客数,S客数構成比,"
'		xStr = xStr & "O平均売上金額,O金額構成比,O平均売上客数,O客数構成比,"
'		xStr = xStr & "'" & Session("LogonID") & "',"
'		xStr = xStr & "'" & cfSetDateTime() & "' "
'		xStr = xStr & "FROM VE_曜日時間別平均売上 "
'		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & Request("selTenpo") & " "
		
'		objConn.EXECUTE xStr
'		if err<>0 then
			'ﾛｰﾙﾊﾞｯｸ
'			objConn.RollbackTrans	
			'ﾒｯｾｰｼﾞ表示
'			call asDisplayMsg(99)
			'データベース接続解除
'			call cfCloseDatabase
'			afDataGet = SQL_NG
'			exit function
'		else
'			call asDisplayMsg(3)
			'ｺﾐｯﾄ
'			objConn.CommitTrans		
	
			'データベース接続解除
'			call cfCloseDatabase
'			afDataGet = SQL_NG
'			exit function
'		end if
		
	else
		'--*---*---ファイル検索--*---*---
		'SQL文作成
		if Request("selTimeKbn")="0" then
			xStr = "SELECT 時間,分,S平均売上金額,S平均売上客数,S金額構成比,S客数構成比 "
		else
			xStr = "SELECT 時間,分,O平均売上金額,O平均売上客数,O金額構成比,O客数構成比 "
		end if
		xStr = xStr & "FROM E_ｼﾌﾄ売上割合F "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd
		xStr = xStr & " AND 店舗CD = " & Request("selTenpo")
		xStr = xStr & " AND 曜日 = " & Request("selWeek")
	
		'データ取得
		afDataGet = cfMkArraySearchData(xStr,agvalDataCnt,agvalDataTbl,true)
	
		'--*---*---ＷＫ領域へデータ格納--*---*---
		select case afDataGet
		case SQL_SUCCESS
			for apintDataCnt = 0 to agvalDataCnt - 1 step 1
				for apintTimeCnt = 0 to agvalTimeCnt - 1 step 1
					if right("0" & trim(agvalDataTbl(0,apintDataCnt)),2) & right("0" & trim(agvalDataTbl(1,apintDataCnt)),2) = trim(agvalTimeTbl(0,apintTimeCnt)) then
						agvalTimeTbl(2,apintTimeCnt) = agvalDataTbl(2,apintDataCnt)             '平均売上金額
						agvalTimeTbl(3,apintTimeCnt) = agvalDataTbl(3,apintDataCnt)             '平均売上客数
						agvalTimeTbl(4,apintTimeCnt) = agvalDataTbl(4,apintDataCnt)             '金額構成比
						agvalTimeTbl(5,apintTimeCnt) = agvalDataTbl(5,apintDataCnt)             '客数構成比
						agcurSumUriGak = agcurSumUriGak + CCur(agvalDataTbl(2,apintDataCnt))    '合計売上金額
						agcurSumUriSu = agcurSumUriSu + CCur(agvalDataTbl(3,apintDataCnt))      '合計売上金額
						exit for
					end if
				next
			next
		end select	
	end if
	

	
end Function
%>

<%
function afGetshiftTime()
'************************************************************************
'*  関数名　　: afGetshiftTime() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（M_ｼﾌﾄ基本）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
	dim apstrEndTime
	dim apstrWkTime
	dim apintCnt
	
	'--*---*---ファイル検索--*---*---
	'SQL文作成
	xStr = "SELECT 分析時間単位,開始時間,終了時間 "
	xStr = xStr & "FROM M_ｼﾌﾄ基本 "
	xStr = xStr & "WHERE 企業CD = " & Session("wk_ComCD")
'	xStr = xStr & " AND 出力時間区分 = " & Request("selTimeKbn")
	
	'データ取得
	afGetshiftTime = cfMkArraySearchData(xStr,agvalDataCnt,agvalDataTbl,true)
	
	'--*---*---ＷＫ領域へデータ格納--*---*---
	select case afGetShiftTime
	case SQL_SUCCESS
		agcurSumUriGak = 0
		agcurSumUriSu = 0
		agvalTimeKbn = agvalDataTbl(0,0)
		apstrWkTime = left(agvalDataTbl(1,0),2) & right(agvalDataTbl(1,0),2)
		apstrEndTime = left(agvalDataTbl(2,0),2) & right(agvalDataTbl(2,0),2)
		apintCnt = 0
		erase agvalTimeTbl
		
		'開始時間か終了時間のどちらかに時間が入ってない場合は、データがないと見なす
		if isNull(Trim(apstrWkTime)) or isNull(Trim(apstrEndTime)) then
			afGetShiftTime = SQL_DATA_NONE
			exit function
		end if
	
		do 
			'終了チェック
'			if agvalTimeKbn = "0" then
'				if left(apstrWkTime,2) = left(apstrEndTime,2) then
'					agvalTimeCnt = apintCnt
'					exit do
'				end if
'			else
'				if apstrWkTime = apstrEndTime then
'					agvalTimeCnt = apintCnt
'					exit do
'				end if
'			end if
			
			'時間単位の編集
			redim preserve agvalTimeTbl(5,apintCnt) 
			agvalTimeTbl(0,apintCnt) = apstrWkTime   '時間
			if agvalTimeKbn = "0" then
				agvalTimeTbl(1,apintCnt) = left(apstrWkTime,2) & "時"
			else
				agvalTimeTbl(1,apintCnt) = left(apstrWkTime,2) & "時" & right(apstrWkTime,2) & "分"
			end if
			agvalTimeTbl(2,apintCnt) = 0           '平均売上金額
			agvalTimeTbl(3,apintCnt) = 0           '平均客数
			agvalTimeTbl(4,apintCnt) = 0.00        '金額構成比
			agvalTimeTbl(5,apintCnt) = 0.00        '客数構成比
			apintCnt = apintCnt + 1
			
			
			'時間の繰り上げ
			if (agvalTimeKbn = "0") or (agvalTimeKbn = "1" and right(apstrWkTime,2) = "30") then
				if cint(left(apstrWkTime,2)) < 23 then
					apstrWkTime = right("0" & (left(apstrWkTime,2) + 1) & "00" ,4)
				else
					apstrWkTime = "0000"
				end if
			else
				apstrWkTime = left(apstrWkTime,2) & "30"
			end if

'24時間対応　2002/01/15 by yamamura  --s
			'終了チェック
			if agvalTimeKbn = "0" then
				if left(apstrWkTime,2) = left(apstrEndTime,2) then
					agvalTimeCnt = apintCnt
					exit do
				end if
			else
				if apstrWkTime = apstrEndTime then
					agvalTimeCnt = apintCnt
					exit do
				end if
			end if
'24時間対応　2002/01/15 by yamamura  --e
			
		loop
	end select
	
end function
%>

<%
Sub asHTML()
'************************************************************************
'*  関数名　　: Sub asHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
dim apintCnt
dim apstrRow

if agvalTimeCnt > 1 then
	apstrRow = "[0]"
else
	apstrRow = ""
end if

'HTML作成
%>
<body onload= "if (<%=agvalTimeCnt%> > 0){frmMeisai.txtAveUriGak<%=apstrRow%>.focus();};frmCommand.submit();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr valign="top">
		<td NOWRAP align="center">			
		<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="<%=agPhase%>">
			<table  height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GE_TABLE_BORDERCOLOR %>" bordercolordark="<% = GE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width="100px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">時間</font></td>
				<td width="100px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">平均売上金額</font></td>
				<td width="100px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">金額構成比(%)</font></td>
				<td width="100px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">平均客数</font></td>
				<td width="100px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">客数構成比(%)</font></td>
				<td width="100px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">客単価</font></td></tr>
   			<%if agvalTimeCnt <> 0 then
				for apintCnt = 0 to agvalTimeCnt - 1 step 1%>
					<tr>
						<td width="100px" height="26px" align="center" bgcolor="<%=GE_TABLE_FIELD %>"><%=agvalTimeTbl(1,apintCnt)%></td>

						<td width="100px" height="26px" bgcolor="<%=GE_TABLE_FIELD %>"align="right">
							<input type="text" name="txtAveUriGak"  maxlength=10 style="width:90px;height:20px;text-align:right" value="<%=formatnumber(agvalTimeTbl(2,apintCnt),0,-1,0,-1)%>"
								onblur="afUriGakProc(<%=apintCnt%>);" onfocus="this.focus();"></td>
						<td width="100px" height="26px" bgcolor="<%=GE_TABLE_FIELD %>"align="right" id=KinKoseihi>
						<%
						if clng(agcurSumUriGak) = 0 then
							Response.Write "0.00"
						else
							Response.Write formatnumber(clng(agvalTimeTbl(2,apintCnt))/clng(agcurSumUriGak) * 100,2,true,false,true) 
						end if
						%>
						</td>
						<td width="100px" height="26px" bgcolor="<%=GE_TABLE_FIELD%>" align="right">
							<input type="text" name="txtAveUriSu"  maxlength=8 style="width:90px;height:20px;text-align:right" value="<%=formatnumber(agvalTimeTbl(3,apintCnt),0,-1,0,-1)%>"  
								onblur="afUriSuProc(<%=apintCnt%>);" onfocus="this.focus();">
							<input type="hidden" name="hidTime" value="<% =agvalTimeTbl(0,apintCnt)%>">
							<input type="hidden" name="hidAveUriGakHi" value="<%=agvalTimeTbl(4,apintCnt)%>">
							<input type="hidden" name="hidAveUriSuHi" value="<%=agvalTimeTbl(5,apintCnt)%>"></td>
						<td width="100px" height="26px" bgcolor="<%=GE_TABLE_FIELD %>"align="right" id=KyakuKoseihi>
						<%
						if clng(agcurSumUriSu) = 0 then
							Response.Write "0.00"
						else
							Response.write formatnumber(clng(agvalTimeTbl(3,apintCnt))/clng(agcurSumUriSu) * 100,2,true,false,true) 
						end if
						%>
						</td>
						<td width="100px" height="26px" bgcolor="<%=GE_TABLE_FIELD %>"align="right" id=KyakuTanka>
						<%
						 if clng(agvalTimeTbl(3,apintCnt)) = 0 then
							Response.Write "0"
						 else
							Response.write formatnumber(clng(agvalTimeTbl(2,apintCnt))/clng(agvalTimeTbl(3,apintCnt)) ,0,true,false,true)
						 end if
						 %>
						 </td></tr>
				<%next
			end if%>

			<tr>
				<td width="100px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">合計</font></td>
				<td width="100px" height="26px" bgcolor="<%=GE_TABLE_TITLE%>" align="right"><font color="white" id="idSumUriGak"><%=formatnumber(agcurSumUriGak,0,-1,0,-1)%></font></td>
				<td width="100px" height="26px" bgcolor="<%=GE_TABLE_TITLE%>" align="right">　</td>
				<td width="100px" height="26px" bgcolor="<%=GE_TABLE_TITLE%>" align="right"><font color="white" id="idSumUriSu"><%=formatnumber(agcurSumUriSu,0,-1,0,-1)%></font></td>
				<td width="100px" height="26px" bgcolor="<%=GE_TABLE_TITLE%>" align="right">　</td>
				<td width="100px" height="26px" bgcolor="<%=GE_TABLE_TITLE%>" align="right"><font color="white" id="idSumUriTanka">
				<%
				if agcurSumUriSu = 0 then
					Response.Write "0"
				else
					Response.Write formatnumber(agcurSumUriGak/agcurSumUriSu,0,true,false,true)
				end if
				%></font></td></tr>
			</table>
			
				<input type="hidden" name="hidvalTimeCnt" value="<%=agvalTimeCnt%>">
				<input type="hidden" name="hidselTenpo" value="<%=Request("selTenpo")%>">
				<input type="hidden" name="hidselWeek" value="<%=Request("selWeek")%>">
				<input type="hidden" name="hidselTimeKbn" value="<%=Request("selTimeKbn")%>">
		</form></td></tr>
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidCommandPhase" value="1"></form>
	</table>
	<%call asEditJAVA%>
</body>
</html>

<%
End sub
%>

<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: true,false
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
call cfFormatNumber


dim apstrRow            '行
dim apstrIdx            '添字
	
if agvalTimeCnt > 1 then
	apstrRow = "[xRow]"
	apstrIdx = "[xIdx]"
else
	apstrRow = ""
	apstrIdx = ""
end if


%>
<script Language="JavaScript">
<!--
	var xSumUriGak;	//売上金額合計
	var xSumUriSu;  //客数合計

	xSumUriGak = <%= agcurSumUriGak %>;
	xSumUriSu = <%= agcurSumUriSu %>;

//平均売上金額のチェック処理と合計算出と編集
function afUriGakProc(xRow){
	var xIdx;
	var xAveUriGakHi;
	var xAveUriGak;
	var tmpNumber;
	
	//平均売上金額のチェック処理
	//空白時　ＺＥＲＯ　表示
	if (frmMeisai.txtAveUriGak<%=apstrRow%>.value == ''){
		frmMeisai.txtAveUriGak<%=apstrRow%>.value = 0;
	}

	//全角数値を半角数値に変換
	if (csFuncToHankaku(document.frmMeisai.txtAveUriGak<%=apstrRow%>)==false){
		return false;
	}

	//数値チェック
	xAveUriGak = cfChgStrToNum(String(frmMeisai.txtAveUriGak<%=apstrRow%>.value));
	
	if (xAveUriGak == null){
		alert("正しい数値を入力して下さい");
		frmMeisai.txtAveUriGak<%=apstrRow%>.focus();
		return false;
	}

	frmMeisai.txtAveUriGak<%=apstrRow%>.value = xAveUriGak

	//桁数チェック		
	if (csFuncIsNumeric2(document.frmMeisai.txtAveUriGak<%=apstrRow%>,8,0)==false){
		return false;
	}

	//マイナスチェック
	if (frmMeisai.txtAveUriGak<%=apstrRow%>.value<0){
		alert("０以上を入力して下さい");
		frmMeisai.txtAveUriGak<%=apstrRow%>.focus();
		return false;
	}

	//平均売上金額の編集
	cfFormatNumber(frmMeisai.txtAveUriGak<%=apstrRow%>,8,0,1,false);

	//合計売上金額の算出
	xSumUriGak = 0;
	for (xIdx = 0; xIdx<=frmMeisai.hidvalTimeCnt.value-1; xIdx++){
		xSumUriGak = Number(xSumUriGak) + Number(cfChgStrToNum(frmMeisai.txtAveUriGak<%=apstrIdx%>.value));
	}

	idSumUriGak.innerText = cfChgNumToStr(Number(xSumUriGak),1);

	//金額構成比の算出
	for (xIdx = 0; xIdx<=frmMeisai.hidvalTimeCnt.value-1; xIdx++){
		tmpNumber = Number(cfChgStrToNum(frmMeisai.txtAveUriGak<%=apstrIdx%>.value))/Number(xSumUriGak)*100;
		tmpNumber = Math.round(tmpNumber * 100);
		tmpNumber = tmpNumber / 100;
		
		if(xSumUriGak == 0){
			tmpNumber = 0;
		}
		KinKoseihi<%=apstrIdx%>.innerText = cfFmtPoint(String(tmpNumber),2);
	}

	//客単価の表示
	afKyakuTanka(xRow);
}


//客単価表示
function afKyakuTanka(xRow){
	var tmpNumber;

	//客単価の算出
	if (frmMeisai.txtAveUriSu<%=apstrRow%>.value == '0' || frmMeisai.txtAveUriGak<%=apstrRow%>.value == '0'){
		tmpNumber = 0;
	}else{
		tmpNumber = Math.round(cfChgStrToNum(frmMeisai.txtAveUriGak<%=apstrRow%>.value) / cfChgStrToNum(frmMeisai.txtAveUriSu<%=apstrRow%>.value));	
	}
	//客単価の表示
	KyakuTanka<%=apstrRow%>.innerText = cfChgNumToStr(tmpNumber,1);


	//合計客単価の算出
	if (xSumUriGak == 0 || xSumUriSu == 0){
		tmpNumber = 0;
	}else{
		tmpNumber = Math.round(xSumUriGak / xSumUriSu);
	}
	//合計客単価の表示
	idSumUriTanka.innerText = cfChgNumToStr(tmpNumber,1);

}


//平均売上客数のチェック処理と合計算出と編集
function afUriSuProc(xRow){
	var xIdx;
	var xAveUriSuHi;
	var xAveUriSu;
	var tmpNumber;
	
	//平均売上客数のチェック処理
	//空白時　ＺＥＲＯ　表示
	if (frmMeisai.txtAveUriSu<%=apstrRow%>.value == ''){
		frmMeisai.txtAveUriSu<%=apstrRow%>.value = 0;
	}
	
	//全角数値を半角数値に変換
	if (csFuncToHankaku(document.frmMeisai.txtAveUriSu<%=apstrRow%>)==false){
		return false;
	}

	//数値チェック
	xAveUriSu = cfChgStrToNum(String(frmMeisai.txtAveUriSu<%=apstrRow%>.value));
	
	if (xAveUriSu == null){
		alert("正しい値を入力して下さい");
		frmMeisai.txtAveUriSu<%=apstrRow%>.focus();
		return false;
	}
	
	frmMeisai.txtAveUriSu<%=apstrRow%>.value = xAveUriSu;

	//桁数チェック		
	if (csFuncIsNumeric2(document.frmMeisai.txtAveUriSu<%=apstrRow%>,6,0)==false){
		return false;
	}

	//マイナスチェック
	if (frmMeisai.txtAveUriSu<%=apstrRow%>.value<0){
		alert("０以上を入力して下さい");
		frmMeisai.txtAveUriSu<%=apstrRow%>.focus();
		return false;
	}

	//平均売上客数の編集
	cfFormatNumber(frmMeisai.txtAveUriSu<%=apstrRow%>,6,0,1,false);

	//合計売上客数の算出
	xSumUriSu = 0;
	for (xIdx = 0; xIdx<=frmMeisai.hidvalTimeCnt.value-1; xIdx++){
		xSumUriSu = Number(xSumUriSu) + Number(cfChgStrToNum(frmMeisai.txtAveUriSu<%=apstrIdx%>.value));
	}

	idSumUriSu.innerText = cfChgNumToStr(Number(xSumUriSu),1);

	//客数構成比の算出
	for (xIdx = 0; xIdx<=frmMeisai.hidvalTimeCnt.value-1; xIdx++){
		tmpNumber = Number(cfChgStrToNum(frmMeisai.txtAveUriSu<%=apstrIdx%>.value))/Number(xSumUriSu)*100;
		tmpNumber = Math.round(tmpNumber * 100);
		tmpNumber = tmpNumber / 100;

		if(xSumUriSu == 0){
			tmpNumber = 0;
		}

		KyakuKoseihi<%=apstrIdx%>.innerText = cfFmtPoint(String(tmpNumber),2);
	}

	//客単価の表示
	afKyakuTanka(xRow);

	
}





//平均売上金額と平均売上客数の合計・構成比の算出と編集
function afCheckProc(){
	var xIdx;
//	var xSumUriGak;
	var xAveUriGakHi;
	var xAveUriGak;
	var xSumUriSu;
	var xAveUriSuHi;
	var xAveUriSu;
	
	//平均売上金額のチェック処理
	for (xIdx = 0; xIdx<=frmMeisai.hidvalTimeCnt.value-1; xIdx++){
		if (frmMeisai.txtAveUriGak<%=apstrIdx%>.value == ''){frmMeisai.txtAveUriGak<%=apstrIdx%>.value = 0;}
		xAveUriGak = frmMeisai.txtAveUriGak<%=apstrIdx%>.value;
		frmMeisai.txtAveUriGak<%=apstrIdx%>.value = cfChgStrToNum(frmMeisai.txtAveUriGak<%=apstrIdx%>.value);
		if (frmMeisai.txtAveUriGak<%=apstrIdx%>.value == 'null'){frmMeisai.txtAveUriGak<%=apstrIdx%>.value = xAveUriGak;alert("正しい値を入力して下さい");frmMeisai.txtAveUriGak<%=apstrIdx%>.focus();return false;}
		if (frmMeisai.txtAveUriGak<%=apstrIdx%>.value>99999999){alert("８桁以上の入力はできません");frmMeisai.txtAveUriGak<%=apstrIdx%>.focus();return false;break;}
		if (csFuncIsBlank(document.frmMeisai.txtAveUriGak<%=apstrIdx%>,"平均売上金額")==false){return false;break;}
		if (csFuncToHankaku(document.frmMeisai.txtAveUriGak<%=apstrIdx%>)==false){return false;break;}
		if (csFuncIsNumeric2(document.frmMeisai.txtAveUriGak<%=apstrIdx%>,8,0)==false){return false;break;}
		if (frmMeisai.txtAveUriGak<%=apstrIdx%>.value<0){alert("０以上を入力して下さい");frmMeisai.txtAveUriGak<%=apstrIdx%>.focus();return false;break;}
	}
	
	//合計売上金額の算出
	xSumUriGak = 0;
	for (xIdx = 0; xIdx<=frmMeisai.hidvalTimeCnt.value-1; xIdx++){
		xSumUriGak = Number(xSumUriGak) + Number(cfChgStrToNum(frmMeisai.txtAveUriGak<%=apstrIdx%>.value));
	}
	idSumUriGak.innerText = cfChgNumToStr(Number(xSumUriGak),1);
	//金額構成比の算出
	for (xIdx = 0; xIdx<=frmMeisai.hidvalTimeCnt.value-1; xIdx++){
		if (Number(cfChgStrToNum(idSumUriGak.innerText)) == 0){
			frmMeisai.hidAveUriGakHi<%=apstrIdx%>.value = 0.00;
		}else{
			xAveUriGakHi = Math.round(Number(cfChgStrToNum(frmMeisai.txtAveUriGak<%=apstrIdx%>.value)) / Number(cfChgStrToNum(idSumUriGak.innerText))*100);
			frmMeisai.hidAveUriGakHi<%=apstrIdx%>.value = Number(xAveUriGakHi)/100;
		}
	}
	
	
	//平均売上金額の編集
	for (xIdx = 0; xIdx<=frmMeisai.hidvalTimeCnt.value-1; xIdx++){
		cfFormatNumber(frmMeisai.txtAveUriGak<%=apstrIdx%>,8,0,1,false);
	}
	
	//平均売上客数のチェック処理
	for (xIdx = 0; xIdx<=frmMeisai.hidvalTimeCnt.value-1; xIdx++){
		if (frmMeisai.txtAveUriSu<%=apstrIdx%>.value == ''){frmMeisai.txtAveUriSu<%=apstrIdx%>.value = 0;}
		xAveUriSu = frmMeisai.txtAveUriSu<%=apstrIdx%>.value;
		frmMeisai.txtAveUriSu<%=apstrIdx%>.value = cfChgStrToNum(frmMeisai.txtAveUriSu<%=apstrIdx%>.value);
		if (frmMeisai.txtAveUriSu<%=apstrIdx%>.value == 'null'){frmMeisai.txtAveUriSu<%=apstrIdx%>.value = xAveUriSu;alert("正しい値を入力して下さい");frmMeisai.txtAveUriSu<%=apstrIdx%>.focus();return false;break;}
		if (frmMeisai.txtAveUriSu<%=apstrIdx%>.value>999999){alert("６桁以上の入力はできません");frmMeisai.txtAveUriSu<%=apstrIdx%>.focus();return false;break;}
		if (csFuncIsBlank(document.frmMeisai.txtAveUriSu<%=apstrIdx%>,"平均売上金額")==false){return false;break;}
		if (csFuncToHankaku(document.frmMeisai.txtAveUriSu<%=apstrIdx%>)==false){return false;break;}
		if (csFuncIsNumeric2(document.frmMeisai.txtAveUriSu<%=apstrIdx%>,6,0)==false){return false;break;}
		if (frmMeisai.txtAveUriSu<%=apstrIdx%>.value<0){alert("０以上を入力して下さい");frmMeisai.txtAveUriSu<%=apstrIdx%>.focus();return false;break;}
	}
	
	//合計売上客数の算出
	xSumUriSu = 0;
	for (xIdx = 0; xIdx<=frmMeisai.hidvalTimeCnt.value-1; xIdx++){
		xSumUriSu = Number(xSumUriSu) + Number(cfChgStrToNum(frmMeisai.txtAveUriSu<%=apstrIdx%>.value));
	}
	idSumUriSu.innerText = cfChgNumToStr(Number(xSumUriSu),1);
	
	//客数構成比の算出
	for (xIdx = 0; xIdx<=frmMeisai.hidvalTimeCnt.value-1; xIdx++){
		if (Number(cfChgStrToNum(idSumUriSu.innerText)) == 0){
			frmMeisai.hidAveUriSuHi<%=apstrIdx%>.value = 0.00;
		}else{
			xAveUriSuHi = Math.round( Number(cfChgStrToNum(frmMeisai.txtAveUriSu<%=apstrIdx%>.value)) / Number(cfChgStrToNum(idSumUriSu.innerText)) * 100);
			frmMeisai.hidAveUriSuHi<%=apstrIdx%>.value = Number(xAveUriSuHi) / 100;
		}
	}
	
	//平均売上客数の編集
	for (xIdx = 0; xIdx<=frmMeisai.hidvalTimeCnt.value-1; xIdx++){
		cfFormatNumber(frmMeisai.txtAveUriSu<%=apstrIdx%>,6,0,1,false);
	}
	
	//更新確認メッセージ表示
	parent.fraKensaku.document.frmKensaku.hidPhase.value=0;
	if (confirm("更新してもよろしいですか？")){
		frmMeisai.submit();
	}
}

<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>

//-->
</script>
<%
End Sub
%>

<%
function afDataTouroku()
'************************************************************************
'*  関数名　　: afDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: true,false
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
	dim apintRecCont
	dim apintCnt
	dim apTime
	dim apAveUriGak
	dim apAveUriSu
	dim apAveUriGakHi
	dim apAveUriSuHi
	Dim xTempArray()
	Dim xTemp
	Dim apstrStartTime
	Dim apstrEndTime
	Dim apstrKbn
	Dim apintResultFlg
	
	afDataTouroku = false
	
	'--*---*---データ取得--*---*---
	apTime = split(Request("hidTime"),",")                   '時刻
	apAveUriGak = split(Request("txtAveUriGak")," ")         '平均売上金額
	apAveUriGakHi = split(Request("hidAveUriGakHi"),",")     '金額構成比
	apAveUriSu = split(Request("txtAveUriSu")," ")           '平均売上客数
	apAveUriSuHi = split(Request("hidAveUriSuHi"),",")       '客数構成比
	
	
	'--*---*---全件削除処理--*---*---
	'SQL文作成
	xStr = "SELECT 開始時間,終了時間 FROM M_ｼﾌﾄ基本 WHERE 企業CD = " & aglngKigyoCd
	apintResultFlg = cfMkArraySearchData(xStr,xTemp,xTempArray,true)		
	select case apintResultFlg
	case SQL_SUCCESS
		apstrStartTime = Replace(xTempArray(0,0),":","")
		apstrEndTime =  Replace(xTempArray(1,0),":","")
	case SQL_DATA_NONE
		call asDisplayMsg(4)
		exit function
	case SQL_NG
		call asDisplayMsg(99)
		exit function
	end select
	
	'データベース接続
	call cfConnectDatabase
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans		
	
	xStr = "DELETE FROM E_ｼﾌﾄ売上割合F "
	xStr = xStr & "WHERE 企業CD = " & Session("wk_ComCD")
	xStr = xStr & " AND 店舗CD = " & cint(Request("hidselTenpo"))
	xStr = xStr & " AND 曜日 = " & Request("hidselWeek")
	xStr = xStr & "AND (RIGHT('00' + CONVERT(varchar,時間),2) + RIGHT('00' + CONVERT(varchar,分),2) < " & apstrStartTime & " "
	if apstrStartTime >= apstrEndTime then
		xStr = xStr & "AND "
	else
		xStr = xStr & "OR "
	end if
	xStr = xStr & "RIGHT('00' + CONVERT(varchar,時間),2) + RIGHT('00' + CONVERT(varchar,分),2) >= " & apstrEndTime & ") "
		
	objConn.EXECUTE xStr,apintRecCont
		
	if err<>0 then
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans	
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	if cint(Request("hidselTimeKbn"))=0 then
		apstrKbn = "S"
	else
		apstrKbn = "O"
	end if
	
	'--*---*---全件登録処理--*---*---
	for apintCnt = 0 to Request("hidvalTimeCnt") - 1 step 1
		'新規登録
		xStr = "SELECT 曜日 FROM E_ｼﾌﾄ売上割合F " & _
			   "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & Request("hidselTenpo") & " " & _
			   "AND 曜日 = " & cint(Request("hidselWeek")) & " " & _
			   "AND 時間 = " & cint(left(trim(apTime(apintCnt)),2)) & " " & _
			   "AND 分 = " & cint(right(trim(apTime(apintCnt)),2)) & " "
		apintResultFlg = cfMkArraySearchData(xStr,xTemp,xTempArray,false)		
		select case apintResultFlg
		case SQL_SUCCESS
			xStr = "UPDATE E_ｼﾌﾄ売上割合F SET "
			xStr = xStr & apstrKbn & "平均売上金額 = " & ccur(trim(apAveUriGak(apintCnt))) & ","
			xStr = xStr & apstrKbn & "金額構成比 = " & ccur(trim(apAveUriGakHi(apintCnt))) & ","
			xStr = xStr & apstrKbn & "平均売上客数 = " & ccur(trim(apAveUriSu(apintCnt))) & ","
			xStr = xStr & apstrKbn & "客数構成比 = " & ccur(trim(apAveUriSuHi(apintCnt))) & ","
			xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID") & "'," 
			xStr = xStr & "更新日付 = '" & cfSetDateTime() & "' " 
			xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & Request("hidselTenpo") & " " 
			xStr = xStr & "AND 曜日 = " & cint(Request("hidselWeek")) & " " 
			xStr = xStr & "AND 時間 = " & cint(left(trim(apTime(apintCnt)),2)) & " " 
			xStr = xStr & "AND 分 = " & cint(right(trim(apTime(apintCnt)),2)) & " "
		case SQL_DATA_NONE
			xStr = "INSERT INTO E_ｼﾌﾄ売上割合F ("
			xStr = xStr & "企業CD,店舗CD,曜日,時間,分,"
			xStr = xStr & apstrKbn & "平均売上金額,"
			xStr = xStr & apstrKbn & "金額構成比,"
			xStr = xStr & apstrKbn & "平均売上客数,"
			xStr = xStr & apstrKbn & "客数構成比,"
			xStr = xStr & "ﾕｰｻﾞID,更新日付"
			xStr = xStr & ") VALUES ("
			xStr = xStr & aglngKigyoCd & ","
			xStr = xStr & Request("hidselTenpo") & ","
			xStr = xStr & Request("hidselWeek") & ","
			xStr = xStr & left(trim(apTime(apintCnt)),2) & ","
			xStr = xStr & right(trim(apTime(apintCnt)),2) & ","
			xStr = xStr & ccur(trim(apAveUriGak(apintCnt))) & ","
			xStr = xStr & ccur(trim(apAveUriGakHi(apintCnt))) & ","
			xStr = xStr & ccur(trim(apAveUriSu(apintCnt))) & ","
			xStr = xStr & ccur(trim(apAveUriSuHi(apintCnt))) & ","
			xStr = xStr & "'" & Session("LogonID") & "',"
			xStr = xStr & "'" & cfSetDateTime() & "')"
		case SQL_NG
			objConn.RollbackTrans
			call asDisplayMsg(99)
			exit function
		end select
		
		
		objConn.EXECUTE xStr,apintRecCont
		
		if err<>0 then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans	
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99)
			exit function
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	next
	
	'ｺﾐｯﾄ
	objConn.CommitTrans		
	
	'データベース接続解除
	call cfCloseDatabase
	
	afDataTouroku = true
	
end Function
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
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "更新が終了しました"
	case 3
		apstrMsg = "再計算が終了しました<br>変更がある場合は検索してデータを修正してください"
	case 4
		apstrMsg = "勤怠基本マスタが登録されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
	</head>
	<body onload = "frmCommand.submit() ">
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidCommandPhase" value="0"></form>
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