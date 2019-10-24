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
<link rel="StyleSheet" type="text/css" href="<%=SELL_STYLESHEET%>">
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
'*  更新履歴　	 : 2001/11/06 Ver 001 版数を001とする  by 中本
'************************************************************************
dim agvalDataTbl()		        'データ保存配列
Dim agvalMeisaiTbl()  	        'データ保存配列(明細)
Dim agvalHirituTbl()	        'データ保存配列(比率)
dim agvalDataCnt		        '検索結果データ件数
Dim agvalHirituCnt		        '検索結果データ件数(比率)
Dim agstrDateN_F				'対象期間FROM
Dim agstrDateN_T				'対象期間TO
Dim agcurNenYosan               '年間予算
Dim aglngGyotaiCd				'業態ｺｰﾄﾞ
Dim aglngTaisyoNendo			'対象年度
 
	'メイン
	call asMain

sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber
	call cfFmtPoint
	
	select case Request("hidPhase")
	case "1"
	'初期表示処理
		call asGetInitData   '初期処理
		call afGetM_Data     'M_月別売上比率ﾃﾞｰﾀ取得
		call asHTML
	case else
	'登録・更新処理
		if afDataTouroku = true then
			call asDisplayMsg("2")
		end if
	end select

End sub

%>
<%
Sub asGetInitData()
'************************************************************************
'*  関数名　　: asGetInitData() 
'*  版数　　　: 001
'*  機能概要　: 初期処理
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/11/06 Ver 1.0.0 版数を001とする  by 中本
'************************************************************************	
	Dim apstrMM        '月
	Dim apintIdx       '添字
	
	'業態コード
	aglngGyotaiCd = Request("selGyotai")
	'対象年度
	aglngTaisyoNendo = clng(Request("selYear"))
	
	'---*---*---明細テーブル作成---*---*---
	Erase agvalMeisaiTbl
	Redim agvalMeisaiTbl(4,12)
	
	call csChangeNendo(aglngTaisyoNendo,right("00" & Request("hidKessanM"),2),right("00" & Request("hidKessanD"),2),Request("hidNendoflg"),Request("hidGetudoFlg"),agstrDateN_F,agstrDateN_T)
	
	apstrMM = left(agstrDateN_F,7)
	apintIdx = 0
	do
		if apintIdx = 12 then
			exit do
		end if
		'当年月度
		agvalMeisaiTbl(0,apintIdx) = apstrMM
		'前年平均売上
		agvalMeisaiTbl(1,apintIdx) = "0"
		'前年構成比
		agvalMeisaiTbl(2,apintIdx) = "0.00"
		'当年平均売上
		agvalMeisaiTbl(3,apintIdx) = "0"
		'当年構成比
		agvalMeisaiTbl(4,apintIdx) = "0.00"
		
		apstrMM = left(DateAdd("m",1,apstrMM & "/01") ,7)
		apintIdx = apintIdx + 1
	loop
	
	'---*---*---合計エリアのクリア---*---*---
	'月
	agvalMeisaiTbl(0,12) = "合計"
	'前年平均売上
	agvalMeisaiTbl(1,12) = "0"
	'前年構成比
	agvalMeisaiTbl(2,12) = "　"
	'当年平均売上
	agvalMeisaiTbl(3,12) = "0"
	'当年構成比
	agvalMeisaiTbl(4,12) = "　"
end Sub
%>

<%
function afGetM_Data()
'************************************************************************
'*  関数名　　: afGetM_Data() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（M_月別売上比率）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2001/11/06 Ver 1.0.0 版数を001とする  by 中本
'************************************************************************
	Dim apintIdx       '添字
	Dim apintIdy       '添字
	Dim apstrSQL       'ＳＱＬ文
	Dim apstrJoken	   '取得項目（金額or客数）			
	
	'--*---*---ファイル検索--*---*---
	'SQL文作成
	if Request("rdoJyoken") = "1" then	
		apstrJoken = "金額"
	else
		apstrJoken = "客数"
	end if

	apstrSQL = "SELECT 年度" 
	for apintIdx = 1 to 12 step 1
		apstrSQL = apstrSQL & ",月" & apstrJoken & apintIdx & _
		                      ",月" & apstrJoken & "比率" & apintIdx
	next
	apstrSQL = apstrSQL & " FROM M_月別売上比率" & _
	                      " WHERE 企業CD = " & Session("wk_ComCD") & _
						  " AND 業態CD = " & aglngGyotaiCd & _
						  " AND (年度 = '" & aglngTaisyoNendo & "'" & _
						  " OR 年度 = '" & aglngTaisyoNendo-1 & "')"
	
	'データ取得
	afGetM_Data = cfMkArraySearchData(apstrSQL,agvalDataCnt,agvalDataTbl,true)
	
	'--*---*---WK領域へデータ格納--*---*---
	select case afGetM_Data
	case SQL_SUCCESS
		for apintIdx = 0 to agvalDataCnt - 1 step 1
			'前年ﾃﾞｰﾀか？
			if clng(agvalDataTbl(0,apintIdx)) = aglngTaisyoNendo-1 then
				if Request("rdoJyoken") = "1" then	
					for apintIdy = 0 to 11 step 1	'金額
						'前年売上
						agvalMeisaiTbl(1,apintIdy) = formatnumber(cCur(agvalDataTbl(1+2*apintIdy,apintIdx))/1000,0,-1,0,-1)
						'前年売上構成比
						agvalMeisaiTbl(2,apintIdy) = agvalDataTbl(2+2*apintIdy,apintIdx)
						'前年売上合計
						agvalMeisaiTbl(1,12) = cCur(agvalMeisaiTbl(1,12)) + formatnumber(cCur(agvalDataTbl(1+2*apintIdy,apintIdx))/1000,0,-1,0,-1)
					next
				else
					for apintIdy = 0 to 11 step 1	'客数
						'前年売上
						agvalMeisaiTbl(1,apintIdy) = agvalDataTbl(1+2*apintIdy,apintIdx)
						'前年売上構成比
						agvalMeisaiTbl(2,apintIdy) = agvalDataTbl(2+2*apintIdy,apintIdx)
						'前年売上合計
						agvalMeisaiTbl(1,12) = cCur(agvalMeisaiTbl(1,12)) + cCur(agvalDataTbl(1+2*apintIdy,apintIdx))
					next
				end if
			else
				if Request("rdoJyoken") = "1" then	
					for apintIdy = 0 to 11 step 1	'金額
						'当年売上
						agvalMeisaiTbl(3,apintIdy) = formatnumber(cCur(agvalDataTbl(1+2*apintIdy,apintIdx))/1000,0,-1,0,-1)
						'当年売上構成比
						agvalMeisaiTbl(4,apintIdy) = cCur(agvalDataTbl(2+2*apintIdy,apintIdx))
						'当年売上合計
						agvalMeisaiTbl(3,12) = cCur(agvalMeisaiTbl(3,12)) + formatnumber(cCur(agvalDataTbl(1+2*apintIdy,apintIdx))/1000,0,-1,0,-1)
					next
				else
					for apintIdy = 0 to 11 step 1	'客数
						'当年売上
						agvalMeisaiTbl(3,apintIdy) = cCur(agvalDataTbl(1+2*apintIdy,apintIdx))
						'当年売上構成比
						agvalMeisaiTbl(4,apintIdy) = cCur(agvalDataTbl(2+2*apintIdy,apintIdx))
						'当年売上合計
						agvalMeisaiTbl(3,12) = cCur(agvalMeisaiTbl(3,12)) + cCur(agvalDataTbl(1+2*apintIdy,apintIdx))
					next
				end if
			end if
		next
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
'*  更新履歴　: 2001/11/06 Ver 1.0.0 版数を001とする  by 中本
'************************************************************************
Dim apintIdx       '添字

'HTML作成
%>
<body onload="frmMidashi.submit();frmCommand.submit();">
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<table WIDTH="600px" height="26px" ALIGN="center" VALIGN="top" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
   		<%for apintIdx = 0 to 11 step 1%>
		<tr>
			<td width="80px" height="26px" align="center" bgcolor="<%=SELL_TABLE_FIELD %>"><%=formatnumber(Right(agvalMeisaiTbl(0,apintIdx),2),0,-1,0,-1)%>月</td>
			<td width="150px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>"><font id="idUriage_Last"><%=formatnumber(agvalMeisaiTbl(1,apintIdx),0,-1,0,-1)%></font>
				<input type="hidden" name="hidUriage_Last" value="<%=formatnumber(agvalMeisaiTbl(1,apintIdx),0,-1,0,-1)%>"></td>
			<td width="100px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>"><font id="idKoseihi_Last"><%=formatnumber(agvalMeisaiTbl(2,apintIdx),2,-1,0,0)%>%</font>
				<input type="hidden" name="hidKoseihi_Last" value="<%=formatnumber(agvalMeisaiTbl(2,apintIdx),2,-1,0,0)%>%"></td>
			<td width="150px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>">
				<input type="text" name="txtUriage_This"  maxlength=11 style="width:100px;height:20px;text-align:right" value="<%=formatnumber(agvalMeisaiTbl(3,apintIdx),0,-1,0,-1)%>"
					onBlur="afUriage_ThisProc(<%=apintIdx%>);" onfocus="this.focus();"></td>
			<td width="100px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>"><font id="idKoseihi_This"><%=formatnumber(agvalMeisaiTbl(4,apintIdx),2,-1,0,0)%>%</font>
				<input type="hidden" name="hidKoseihi_This" value="<%=formatnumber(agvalMeisaiTbl(4,apintIdx),2,-1,0,0)%>"></td>
		<%next%>
		</tr>
		<input type="hidden" name="hidselYear" value="<%=Request("selYear")%>">
		<input type="hidden" name="rdoJyoken" value="<%=Request("rdoJyoken")%>">
		<input type="hidden" name="hidselGyotai" value="<%=aglngGyotaiCd%>">
		</table>
	</form>

	<center><input type="button" value="前年情報をCOPY" style="WIDTH: 130px" id="copy" name="btnCopy" 
				onclick="afCopy_LastData();"></center>	

	<form action="midashi.asp" method="POST" name="frmMidashi" onsubmit="return false" target="fraMidashi">
		<input type="hidden" name="rdoJyoken" value="<%=Request("rdoJyoken")%>">
		<input type="hidden" name="idSumUriage_Last" value="<%=formatnumber(agvalMeisaiTbl(1,12),0,-1,0,-1)%>">
		<input type="hidden" name="idSumKoseihi_Last" value="<%=agvalMeisaiTbl(2,12)%>">
		<input type="hidden" name="idSumUriage_This" value="<%=formatnumber(agvalMeisaiTbl(3,12),0,-1,0,-1)%>">
		<input type="hidden" name="idSumKoseihi_This" value="<%=agvalMeisaiTbl(4,12)%>">
	</form>
	<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
		<input type="hidden" name="hidKosinPhase" value="1">
	</form>
	<%call asEditJAVA%>
</body>
</html>

<%
End sub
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
'*  更新履歴　: 2001/11/06 Ver 1.0.0 版数を001とする  by 中本
'************************************************************************
	Dim apintRecCont   '
	Dim apcurUriage    '当月売上格納領域
	Dim apintIdx       '添字
	Dim apstrSQL       'SQL文
	Dim apstrJoken	   '取得項目（金額or客数）			
	Dim apstrNOTJoken  '取得項目ではない項目（金額or客数）			
	Dim apcurKoseihi   '当月売上構成比
	
	afDataTouroku = false
	
	'--*---*---データ取得---*---*---
	apcurUriage = split(Request("txtUriage_This")," ")		'売上
	apcurKoseihi = split(Request("hidKoseihi_This"),",")	'構成比
	
	'業態コード
	aglngGyotaiCd = Request("hidselGyotai")
	'対象年度
	aglngTaisyoNendo = clng(Request("hidselYear"))

	if Request("rdoJyoken") = "1" then
		apstrJoken = "金額"
		apstrNOTJoken = "客数"
	else
		apstrJoken = "客数"
		apstrNOTJoken = "金額"
	end if

	'データベース接続
	call cfConnectDatabase
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans		
	
	'---------------------------------------------M_月別売上比率への登録更新処理
	'--*---*---データ検索---*---*---
	'SQL文作成
	apstrSQL = "SELECT 企業CD FROM M_月別売上比率 "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & Session("wk_ComCD")
	apstrSQL = apstrSQL & " AND 業態CD = " & aglngGyotaiCd
	apstrSQL = apstrSQL & " AND 年度 = " & aglngTaisyoNendo
		
	objRS.Open apstrSQL,objConn,3
		
	if err<>0 then
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans	
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	end if
	
	if objRS.eof then
		'--*---*---登録処理---*---*---
		apstrSQL = "INSERT INTO M_月別売上比率 (" & _
		           "企業CD,業態CD,年度"
		for apintIdx = 1 to 12 step 1 
			apstrSQL = apstrSQL & ",月" & apstrJoken & cstr(apintIdx) & ",月" & apstrJoken & "比率" & cstr(apintIdx)
			apstrSQL = apstrSQL & ",月" & apstrNOTJoken & cstr(apintIdx) & ",月" & apstrNOTJoken & "比率" & cstr(apintIdx)
		next
		apstrSQL = apstrSQL & ",ﾕｰｻﾞID,更新日付"
		apstrSQL = apstrSQL & ") VALUES ("
		apstrSQL = apstrSQL & Session("wk_ComCD") & ","
		apstrSQL = apstrSQL & aglngGyotaiCd & ","
		apstrSQL = apstrSQL & aglngTaisyoNendo 
		if Request("rdoJyoken") = "1" then
			for apintIdx = 0 to 11 step 1	'金額 
				apstrSQL = apstrSQL & "," & CCur(trim(apcurUriage(apintIdx))) * 1000 
				apstrSQL = apstrSQL & "," & CCur(trim(apcurKoseihi(apintIdx))) 
				apstrSQL = apstrSQL & ",0,0"
			next
		else
			for apintIdx = 0 to 11 step 1	'客数 
				apstrSQL = apstrSQL & "," & CCur(trim(apcurUriage(apintIdx)))  
				apstrSQL = apstrSQL & "," & CCur(trim(apcurKoseihi(apintIdx))) 
				apstrSQL = apstrSQL & ",0,0"
			next
		end if
		apstrSQL = apstrSQL & ",'" & Session("LogonID") & "'"
		apstrSQL = apstrSQL & ",'" & cfSetDateTime() & "')"
			
		objConn.EXECUTE apstrSQL,apintRecCont
			
		if err<>0 then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans	
			CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99)
			exit function
		else
			CALL csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	else
		'--*---*---更新処理---*---*---
		apstrSQL = "UPDATE M_月別売上比率 SET "
		if Request("rdoJyoken") = "1" then
			for apintIdx = 1 to 12 step 1	'金額 
				apstrSQL = apstrSQL & "月金額" & cstr(apintIdx) & "=" & CCur(trim(apcurUriage(apintIdx-1))) * 1000
				apstrSQL = apstrSQL & ",月金額比率" & cstr(apintIdx) & "=" & CCur(trim(apcurKoseihi(apintIdx-1))) & ","
			next
		else
			for apintIdx = 1 to 12 step 1	'客数 
				apstrSQL = apstrSQL & "月客数" & cstr(apintIdx) & "=" & CCur(trim(apcurUriage(apintIdx-1))) 
				apstrSQL = apstrSQL & ",月客数比率" & cstr(apintIdx) & "=" & CCur(trim(apcurKoseihi(apintIdx-1))) & ","
			next
		end if
		apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "',"
		apstrSQL = apstrSQL & "更新日付 = '" & cfSetDateTime() & "' "
		apstrSQL = apstrSQL & "WHERE 企業CD = " & Session("wk_ComCD")
		apstrSQL = apstrSQL & " AND 業態CD = " & aglngGyotaiCd
		apstrSQL = apstrSQL & " AND 年度 = " & aglngTaisyoNendo 
			
		objConn.EXECUTE apstrSQL,apintRecCont
			
		if err<>0 then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans	
			CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99)
			exit function
		else
			CALL csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	end if
		
	'クローズ
	objRS.close
	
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
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 中本
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
	</head>
	<body onload = "frmMidashi.submit();frmCommand.submit();">
		<form name="frmMidashi" method="post" action="../null.asp" target="fraMidashi"></form>
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidKosinPhase" value="0">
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

<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: true,false
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 中本
'************************************************************************
dim apIdx               '添字
dim apIdy               '添字
dim apstrData           ' 

%>
<script Language="JavaScript">
<!--

var xIdx;                            //添字
var xWkData;                         //ＷＫ領域
var xLen;                            //Ｌｅｎｇｔｈ
var xStr;                            //文字格納領域
	
//---*---*---当年平均売上よりポインタを失った時の処理---*---*---
function afUriage_ThisProc(xRow){
	
	//当年平均売上のチェック処理
	if (frmMeisai.txtUriage_This[xRow].value == ''){frmMeisai.txtUriage_This[xRow].value = 0;}
	xWkData = frmMeisai.txtUriage_This[xRow].value;
	frmMeisai.txtUriage_This[xRow].value = cfChgStrToNum(frmMeisai.txtUriage_This[xRow].value);
	if (frmMeisai.txtUriage_This[xRow].value == 'null'){frmMeisai.txtUriage_This[xRow].value = xWkData;alert("正しい値を入力して下さい");frmMeisai.txtUriage_This[xRow].focus();return false;}
	if (frmMeisai.txtUriage_This[xRow].value>999999999){alert("９桁以上の入力はできません");frmMeisai.txtUriage_This[xRow].focus();return false;}
	if (csFuncIsBlank(document.frmMeisai.txtUriage_This[xRow],"当年平均売上")==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtUriage_This[xRow])==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtUriage_This[xRow],9,0)==false){return false;}
	if (frmMeisai.txtUriage_This[xRow].value<0){alert("０以上を入力して下さい");frmMeisai.txtUriage_This[xRow].focus();return false;}
	
	//編集処理
	afHensyuProc();
	
	//当年平均売上の編集
	cfFormatNumber(frmMeisai.txtUriage_This[xRow],9,0,1,false);
}

//---*---*---チェック処理---*---*---
function afCheckProc(){
	
	//当年平均売上のチェック処理
	for (xIdx = 0; xIdx<=11; xIdx++){
		if (frmMeisai.txtUriage_This[xIdx].value == ''){frmMeisai.txtUriage_This[xIdx].value = 0;}
		xWkData = frmMeisai.txtUriage_This[xIdx].value;
		frmMeisai.txtUriage_This[xIdx].value = cfChgStrToNum(frmMeisai.txtUriage_This[xIdx].value);
		if (frmMeisai.txtUriage_This[xIdx].value == 'null'){frmMeisai.txtUriage_This[xIdx].value = xWkData;alert("正しい値を入力して下さい");frmMeisai.txtUriage_This[xIdx].focus();return false;}
		if (frmMeisai.txtUriage_This[xIdx].value>999999999){alert("９桁以上の入力はできません");frmMeisai.txtUriage_This[xIdx].focus();return false;break;}
		if (csFuncIsBlank(document.frmMeisai.txtUriage_This[xIdx],"当年平均売上")==false){return false;break;}
		if (csFuncToHankaku(document.frmMeisai.txtUriage_This[xIdx])==false){return false;break;}
		if (csFuncIsNumeric2(document.frmMeisai.txtUriage_This[xIdx],9,0)==false){return false;break;}
		if (frmMeisai.txtUriage_This[xIdx].value<0){alert("０以上を入力して下さい");frmMeisai.txtUriage_This[xIdx].focus();return false;break;}
	}
	
	//編集処理
	afHensyuProc();
	
	//当年平均売上の編集
	for (xIdx = 0; xIdx<=11; xIdx++){
		cfFormatNumber(frmMeisai.txtUriage_This[xIdx],9,0,1,false);
	}
}

//---*---*---当年平均売上の合計と前年予算比と構成比の算出・年間予算に反映---*---*---
function afHensyuProc(){
	var xSumUriage_This;	//合計当月予算比格納領域
	var xYosanhi;			//予算比格納領域
	var xNenYosan;			//年間予算
	
	//合計当年平均売上の算出
	xSumUriage_This = 0;
	for (xIdx = 0; xIdx<=11; xIdx++){
		xSumUriage_This = Number(xSumUriage_This) + Number(cfChgStrToNum(frmMeisai.txtUriage_This[xIdx].value));
	}
	parent.fraMidashi.idSumUriage_This.innerText = cfChgNumToStr(Number(xSumUriage_This),1);
	
	//構成比の算出
	for (xIdx = 0; xIdx<=11; xIdx++){
		if (xSumUriage_This == 0){
			xWkData = "0.00";
		}else{
			xWkData = Math.round(Number(cfChgStrToNum(frmMeisai.txtUriage_This[xIdx].value)) / Number(xSumUriage_This) * 100 * 100);
			xWkData =  Number(xWkData) / 100;
		}
		idKoseihi_This[xIdx].innerText = cfFmtPoint(String(xWkData),2) + "%";
		frmMeisai.hidKoseihi_This[xIdx].value = cfFmtPoint(String(xWkData),2);
		
	}
}

//---*---*---更新処理開始---*---*---
function afKosinProc(){
	//チェック処理
	if (afCheckProc() == false){return false;}
	
	//更新確認メッセージ表示
	if (confirm("更新してもよろしいですか？")){
		parent.fraKensaku.document.frmKensaku.hidPhase.value=2;
		frmMeisai.submit();
	}
}

function afCopy_LastData(){
	//前年情報コピー
	var xflg;
	var i = 0;
	while(i < 12)
	{
		if ((frmMeisai.txtUriage_This[i].value)==0){}else{break;}
		i++; 
	}
	if (i==12){
		if (confirm("前年情報を複写してよろしいですか?")==false){return false;}
	}else{
		if (confirm("当年度にすでに入力数値がありますが、前年情報を複写してよろしいですか?")==false){return false;}
	}
	var xObject;
	i = 0;
	while(i < 12)
	{	//移送
		afCopy(i)
		i++;				
	}
		
	//前年の売上合計を当年売上合計に移送
	document.frmMidashi.idSumUriage_This.innerText = document.frmMidashi.idSumUriage_Last.value;
	parent.fraMidashi.idSumUriage_This.innerText = document.frmMidashi.idSumUriage_Last.value;
	
	return true;
}
function afCopy(xIdx){
	//前年のデータを当年に移送
	frmMeisai.txtUriage_This[xIdx].value = frmMeisai.hidUriage_Last[xIdx].value;	
	idKoseihi_This[xIdx].innerText = frmMeisai.hidKoseihi_Last[xIdx].value;
	frmMeisai.hidKoseihi_This[xIdx].value = frmMeisai.hidKoseihi_Last[xIdx].value;
}

<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>

//-->
</script>
<%
End Sub
%>