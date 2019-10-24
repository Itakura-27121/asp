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
function CommandRedraw()
{
	parent.fraCommand.location.href="command.asp?hidKosinPhase=1";
}
function CommandRedrawNOT()
{
	parent.fraCommand.location.href="command.asp?hidKosinPhase=0";
}
function afKoushin_Chk(){
	//更新前入力チェック
	var xObject;
	var i = 0;
	while(i < 7)
		{
			if(afChgUriage(i)==false){
			document.frmMeisai.elements['uriageT' + i].focus();
			return false;
			break;}
			i++;
				
		}
	if (confirm("更新しますか?")==false){return false;}
	return true;
}
function afChgUriage(xapintidx){
	//当年平均売上入力時、入力チェック
	var xObject =  document.frmMeisai.elements['uriageT' + xapintidx];		//入力項目
	var xValue = document.frmMeisai.elements['uriageT' + xapintidx].value; 	//入力値
	var xSum = document.frmMeisai.hidSum.value;								//合計
	var xHid = document.frmMeisai.elements['hiduriageT' + xapintidx].value; //隠し項目(前回入力値)
	var xLen;
	var xMozi;
	var xv;
	
	xSum = eval(xSum) - eval(xHid);		//合計-隠し入力値
	document.frmMeisai.hidSum.value = xSum;		//合計セット(隠し):"999999"
	iduriageT7.innerHTML = afCanma(xSum);			//合計セット(カンマ編集):"999,999"
	document.frmMeisai.elements['hiduriageT' + xapintidx].value = 0;
	
	//---------------------入力値のチェック
	if (xObject.value == ''){xObject.value = 0;}
	if (csFuncToHankaku(xObject)==false){return false;}
	if (csFuncIsBlank(xObject,"当年平均売上")==false){return false;}
	xLen = xValue.lastIndexOf(",",xValue.length);
	if ((xLen>0)==true){
		xv = xValue.split(",");
		xMozi = xv[0];
		for (var i=1; i < xv.length; i++){
			xMozi = xMozi + xv[i];}
		document.frmMeisai.elements['uriageT' + xapintidx].value = xMozi;
						}
	if (csFuncIsNumeric2(xObject,6,0)==false){return false;}		
	if (afPluschk(xObject)==false){return false;}
	//---------------------
		
	xSum = eval(xSum) + eval(xObject.value);    //合計+新規入力値
	
	document.frmMeisai.hidSum.value = xSum;		//合計セット(隠し):"999999"
	iduriageT7.innerHTML = afCanma(xSum);			//合計セット(カンマ編集):"999,999"
	
	document.frmMeisai.elements['hiduriageT' + xapintidx].value = xObject.value;		//入力値(隠し):"999999"
	document.frmMeisai.elements['uriageT' + xapintidx].value = afCanma(xObject.value);	//入力値(カンマ編集):"999,999"
	
	afChghiritu();	//構成比計算
}
function afChghiritu(){
	//構成比計算
	var xSum = document.frmMeisai.hidSum.value;			//合計
	var i = 0;
	var xKou;
	
	while(i<7){
		var xVal = document.frmMeisai.elements['hiduriageT' + i].value;  
		xKou = '' + eval(xVal) / eval(xSum) * 100 + '' 	//構成比計算
		if (xSum==0){
		xKou = '0.00'
		}else{
		xKou = cfFmtPoint(xKou,2)				//フォーマット
		}
		document.frmMeisai.elements['hidhirituT' + i].value = xKou;   //構成比(隠し)
		switch (i) {
		case 0 :
			idTK0.innerHTML = xKou + '%';							//構成比表示:"999.99%"
			break;
		case 1 :
			idTK1.innerHTML = xKou + '%';							//構成比表示:"999.99%"
			break;
		case 2 :
			idTK2.innerHTML = xKou + '%';							//構成比表示:"999.99%"
			break;
		case 3 :
			idTK3.innerHTML = xKou + '%';							//構成比表示:"999.99%"
			break;
		case 4 :
			idTK4.innerHTML = xKou + '%';							//構成比表示:"999.99%"
			break;
		case 5 :
			idTK5.innerHTML = xKou + '%';							//構成比表示:"999.99%"
			break;
		case 6 :
			idTK6.innerHTML = xKou + '%';							//構成比表示:"999.99%"
			break;
		default :
			break;
			}	
			i++;
	}
}
function afPreCopy(){
	//前年情報コピー
	var xflg;
	var i = 0;
	while(i < 7)
	{
		if ((document.frmMeisai.elements['uriageT' + i].value)==0){}else{break;}
		i++; 
	}
	if (i==7){
		if (confirm("前年情報を複写してよろしいですか?")==false){return false;}
	}else{
		if (confirm("当年度にすでに入力数値がありますが、前年情報を複写してよろしいですか?")==false){return false;}
	}
	var xObject;
	i = 0;
	while(i < 7)
		{	//移送
			afCopy(i)
			i++;				
		}
	//構成比の移送
	idTK0.innerHTML = idZK0.innerHTML 
	idTK1.innerHTML = idZK1.innerHTML 
	idTK2.innerHTML = idZK2.innerHTML 
	idTK3.innerHTML = idZK3.innerHTML
	idTK4.innerHTML = idZK4.innerHTML 
	idTK5.innerHTML = idZK5.innerHTML 
	idTK6.innerHTML = idZK6.innerHTML 
	//前年の売上合計を当年売上合計に移送
	iduriageT7.innerHTML = idZU7.innerHTML	
	document.frmMeisai.hidSum.value = cfChgStrToNum(idZU7.innerHTML);		//合計セット(隠し):"999999"
	
	//11/12追加
	document.frmMeisai.selToujitu.value  = document.frmMeisai.hidZenTou.value
	document.frmMeisai.selZenjitu.value = document.frmMeisai.hidZenZen.value
	
	return true
}
function afCopy(xindex){
	//前年の隠しデータを当年に移送
	var xZUri = document.frmMeisai.elements['hiduriageZ' + xindex].value;
	var xZritu = document.frmMeisai.elements['hidhirituZ' + xindex].value;
	
	document.frmMeisai.elements['hidhirituT' + xindex].value = xZritu;   //構成比(隠し)
	document.frmMeisai.elements['hiduriageT' + xindex].value = xZUri;         //売上隠し
	document.frmMeisai.elements['uriageT' + xindex].value = afCanma(xZUri);	//売上カンマ編集
}

<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>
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
function afCanma(xNum)
{	
	/* カンマ編集を行う */
	var xNumeric;
	var v_point;
	var v_result = "";
	var v_offset = 0;
	
	if (xNum < 0){v_offset = 1;}		
	xNumeric = String(xNum);
	v_point = xNumeric.indexOf(".", 0);

	
	if (v_point >=0){
		v_result = xNumeric.substring(v_point, xNumeric.length);
		v_point = v_point - 1;
	} else {
		v_point = xNumeric.length - 1;
	}
		
	for (var i=v_point; i>=v_offset;){
		for (var j=0; j<3; j++){
			v_result = xNumeric.charAt(i--) + v_result;
			if (i < v_offset){break;}
		}
		if (j == 3){v_result = "," + v_result;}
	}
	if (xNum >= 0){}else{
		v_result = "-" + v_result
	}
	return(v_result);
}
//-->
</script>

</head>

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2001/11/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim agvalDataTbl()		        'データ保存配列
Dim agvalMeisaiTbl()  	        'データ保存配列(明細)
Dim agvalDataCnt		        '検索結果データ件数
Dim agintGyotaiCD               '業態CD
Dim agstrNengetu				'対象年度
Dim agintJyouken				'検索条件
Dim agintToujitu				'当年の祝祭日当日の曜日区分
Dim agintZenjitu				'当年の祝祭日前日の曜日区分
Dim agintZenToujitu				'前年の祝祭日当日の曜日区分
Dim agintZenZenjitu				'前年の祝祭日前日の曜日区分
Dim agstrHeadZ
Dim agstrHeadT
Dim agstrSysDate
Dim agstrSessionID
Dim agintError
Dim agstrsql

	'メイン
	call asMain

sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	call cfFormatNumber
	call cfFmtPoint
	
	agintGyotaiCD = Request("selGyotai")
	agstrNengetu = Request("selYear")
	agintJyouken = Request("rdoJyoken")
	agstrSysDate = cfSetdatetime()				'更新日付
	agstrSessionID = Session("LogonID")			'セッションID
	
	select case Request("hidPhase")
	case "0"
	'初期表示処理
		call asGetInitData   '初期処理
		if afGetDate = false then	 '該当データ取得
			call asDisplayMsg("99")
			exit sub
		end if
		call asHTML
	case "1"
	'登録・更新処理
		if afDataTouroku = false then
			call asDisplayMsg(agintError)
			exit sub
		end if
		call asDisplayMsg("2")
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
'*  更新履歴　: 2001/11/07 Ver 1.0.0 版数を001とする  by 宮城
'************************************************************************	
	Dim apstrYoubiNM   '曜日
	Dim apintIdx       
	
	agintToujitu = 1	'初期値	
	agintZenjitu = 1	'初期値	
	agintZenToujitu = 1	'初期値	
	agintZenZenjitu = 1	'初期値	
	'---*---*---明細テーブル作成---*---*---
	Erase agvalMeisaiTbl
	
	Redim agvalMeisaiTbl(5,7)
	
	apintIdx = 0
	for apintidx = 0 to 6
		'曜日名取得
		call afGetYoubiNM(cint(apintidx)+1,apstrYoubiNM)
		'曜日区分
		agvalMeisaiTbl(0,apintIdx) = cint(apintidx)+1
		'曜日名
		agvalMeisaiTbl(1,apintIdx) = apstrYoubiNM
		'前年平均売上
		agvalMeisaiTbl(2,apintIdx) = "0"
		'前年構成比
		agvalMeisaiTbl(3,apintIdx) = "0.00"
		'当年平均売上
		agvalMeisaiTbl(4,apintIdx) = "0"
		'当年構成比
		agvalMeisaiTbl(5,apintIdx) = "0.00"
	next
	
	'---*---*---合計エリアのクリア---*---*---
	'曜日区分
	agvalMeisaiTbl(0,7) = "0"
	'曜日名(合計)
	agvalMeisaiTbl(1,7) = "合計"
	'前年平均売上
	agvalMeisaiTbl(2,7) = "0"
	'前年構成比
	agvalMeisaiTbl(3,7) = ""
	'当年平均売上
	agvalMeisaiTbl(4,7) = "0"
	'当年構成比
	agvalMeisaiTbl(5,7) = ""
	
end Sub
%>

<%
function afGetDate()
'************************************************************************
'*  関数名　　: afGetDate() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（A_曜日別売上比率F）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2001/11/07 Ver 1.0.0 版数を001とする  by 宮城
'************************************************************************
	Dim apintIdx       '添字
	Dim apintindex	   '添え字
	Dim apintCNT	   '項目番号
	Dim apstrDateNM	   '項目名	
	Dim apstrSQL       'ＳＱＬ文
	Dim aplngGoukeiT
	Dim aplngGoukeiZ
	
	afGetDate = false
	'--*---*---ファイル検索--*---*---
	'SQL文作成
	if agintJyouken = "1" then
		apstrDateNM = "曜日金額"
		agstrHeadZ = "前年平均売上金額"
		agstrHeadT = "当年平均売上金額"
	else
		apstrDateNM = "曜日客数"
		agstrHeadZ = "前年平均客数"
		agstrHeadT = "当年平均客数"
	end if
	
	apstrSQL = "SELECT 年度," & apstrDateNM & "1," & apstrDateNM & "2," & apstrDateNM & "3," & apstrDateNM & "4," & _
			   "" & apstrDateNM & "5," & apstrDateNM & "6," & apstrDateNM & "7," & apstrDateNM & "比率1," & _
			   "" & apstrDateNM & "比率2," & apstrDateNM & "比率3," & apstrDateNM & "比率4," & apstrDateNM & "比率5," & _
			   "" & apstrDateNM & "比率6," & apstrDateNM & "比率7,祝祭当日計算ﾌﾗｸﾞ,祝祭前日計算ﾌﾗｸﾞ " & _
			   "FROM M_曜日別売上比率 " & _
			   "WHERE 企業CD = " & Session("wk_ComCD") & " AND " & _
			   "業態CD = " & agintGyotaiCD & " AND " & _
			   "(年度 = " & agstrNengetu & " OR 年度 = " & CINT(agstrNengetu) - 1 & ") " & _
			   "ORDER BY 年度"
	
	'検索データの取得
	select case cfMkArraySearchData(apstrSQL,agvalDataCnt,agvalDataTbl,True)
	case SQL_NG
	'エラー
		exit function
	case SQL_DATA_NONE
	'該当データ無し
		afGetDate = true
		exit function
	end select
	aplngGoukeiT = 0
	aplngGoukeiZ = 0
	'--*---*---ＷＫ領域へデータ格納--*---*---
	for apintIdx = 0 to ubound(agvalDataTbl,2)
		if cdate(agvalDataTbl(0,apintIdx)) = cdate(agstrNengetu) then
			apintCNT = 4		'当年度
			agintToujitu = agvalDataTbl(15,apintIdx)	'祝祭日当日
			agintZenjitu = agvalDataTbl(16,apintIdx)	'祝祭日前日
		else
			apintCNT = 2		'前年度
			agintZenToujitu = agvalDataTbl(15,apintIdx)	'祝祭日当日(前年)
			agintZenZenjitu = agvalDataTbl(16,apintIdx)	'祝祭日前日(前年)
		end if
		for apintindex = 1 to 14
			if apintindex <= 7 then
				agvalMeisaiTbl(apintCNT,cint(apintindex)-1) = agvalDataTbl(apintindex,apintIdx)
				if apintCNT = 4 then
					aplngGoukeiT = clng(aplngGoukeiT) + clng(agvalDataTbl(apintindex,apintIdx))
				else
					aplngGoukeiZ = clng(aplngGoukeiZ) + clng(agvalDataTbl(apintindex,apintIdx))
				end if
			else					
				agvalMeisaiTbl(cint(apintCNT)+1,cint(apintindex)-8) = cstr(FormatNumber(agvalDataTbl(apintindex,apintIdx),2)) 
			end if
		next
	next
	agvalMeisaiTbl(2,7) = aplngGoukeiZ	'前年売上合計
	agvalMeisaiTbl(4,7) = aplngGoukeiT	'当年売上合計
	
	afGetDate = true
end function

Sub asHTML()
'************************************************************************
'*  関数名　　: Sub asHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/07 Ver 1.0.0 版数を001とする  by 宮城
'************************************************************************
Dim apintIdx       '添字
Dim aplngGoukei    '合計値
Dim apstrNM		   '曜日名

aplngGoukei = 0
'HTML作成
%>
<body onload="CommandRedraw();">
	<form action="meisai.asp?hidPhase=1" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<table WIDTH="500px" height="20px" ALIGN="center" VALIGN="top" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr height="20px">
			<td width="80px"  align="center" bgcolor="<%=SELL_TABLE_TITLE %>"><font  color="white">曜日</font></td>
			<td width="130px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>"><font  color="white"><%=agstrHeadZ%></font></td>
			<td width="80px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>"><font  color="white">構成比</font></td>
			<td width="130px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>"><font  color="white"><%=agstrHeadT%></font></td>
			<td width="80px" align="center" bgcolor="<%=SELL_TABLE_TITLE %>"><font  color="white">構成比</font></td>
		</tr>
		<%for apintidx = 0 to ubound(agvalMeisaiTbl,2)-1%>
			<tr>
				<td width="80px"  align="center" bgcolor="<%=SELL_TABLE_FIELD %>">
					<label ><%=agvalMeisaiTbl(1,apintidx)%></label></td>
				<td width="130px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>">
					<label id="idZU<%=apintidx%>"><%=cfChgKingaku(agvalMeisaiTbl(2,apintidx))%></label></td>
				<td width="80px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>">
					<label id="idZK<%=apintidx%>"><%=agvalMeisaiTbl(3,apintidx)%>%</label></td>
				<td width="130px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>">
					<input type="text" style="width:90px;height:20px;text-align:right"  maxlength="7" name="uriageT<%=apintidx%>" value="<%=cfChgKingaku(agvalMeisaiTbl(4,apintidx))%>" onchange="afChgUriage(<%=apintidx%>);"></td>
				<td width="80px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>">
					<label id="idTK<%=apintidx%>"><%=agvalMeisaiTbl(5,apintidx)%>%</label></td>
			</tr>
			<input type="hidden" name="hiduriageZ<%=apintidx%>" value="<%=agvalMeisaiTbl(2,apintidx)%>">
			<input type="hidden" name="hidhirituZ<%=apintidx%>" value="<%=agvalMeisaiTbl(3,apintidx)%>">
			<input type="hidden" name="hiduriageT<%=apintidx%>" value="<%=agvalMeisaiTbl(4,apintidx)%>">
			<input type="hidden" name="hidhirituT<%=apintidx%>" value="<%=agvalMeisaiTbl(5,apintidx)%>">
			<%aplngGoukei = aplngGoukei + ccur(agvalMeisaiTbl(4,apintidx))
		next%>
		<tr height="20px">
			<td width="80px"  align="center" bgcolor="<%=SELL_TABLE_FIELD %>">
				<label><%=agvalMeisaiTbl(1,7)%></label></td>
			<td width="130px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>">
				<label id="idZU7"><%=cfChgKingaku(agvalMeisaiTbl(2,7))%></label></td>
			<td width="80px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>">
				<label id="idZK7">　　</label></td>
			<td width="130px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>">
				<label id="iduriageT7"><%=agvalMeisaiTbl(4,7)%></label>
			<td width="80px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>">
				<label id="idTK7">　　</label></td></tr></table>
		<table WIDTH="500px" height="20px" ALIGN="center" VALIGN="top" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
				<tr><%call afGetYoubiNM(cint(agintZenToujitu),apstrNM)%>
				<td  WIDTH="170px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_TITLE %>"><font  color="white">前年の祝祭日当日の扱い</font></td>
				<td  WIDTH="80px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>"><label id="idZenTou"><%=apstrNM%></label></td>
				<td WIDTH="170px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_TITLE %>"><font  color="white">当年の祝祭日当日の扱い</font></td>
				<td WIDTH="80px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>"><select size='1' name='selToujitu' style='HEIGHT: 20px; WIDTH: 70px'>
					<%for apintidx= 1 to 7
						call afGetYoubiNM(apintidx,apstrNM)
						if apintidx = cint(agintToujitu) then%>
						<option value="<% = apintidx %>" selected><%=apstrNM%></option>
						<%else%>
						<option value="<% = apintidx %>"><%=apstrNM%></option>
						<%end if%>
					<%next%>
					</select></td></tr>
				<tr><%call afGetYoubiNM(cint(agintZenZenjitu),apstrNM)%>
				<td WIDTH="170px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_TITLE %>"><font  color="white">前年の祝祭日前日の扱い</font></td>
				<td WIDTH="80px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>"><label id="idZenZen"><%=apstrNM%></label></td>
				<td WIDTH="170px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_TITLE %>"><font  color="white">当年の祝祭日前日の扱い</font></td>
				<td WIDTH="80px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>"><select size='1' name='selZenjitu' style='HEIGHT: 20px; WIDTH: 70px'>
					<%for apintidx= 1 to 7
						call afGetYoubiNM(apintidx,apstrNM)
						if apintidx = cint(agintZenjitu) then%>
						<option value="<% = apintidx %>" selected><%=apstrNM%></option>
						<%else%>
						<option value="<% = apintidx %>"><%=apstrNM%></option>
						<%end if%>
					<%next%>
					</select></td></tr></table>
		
		<input type="hidden" name="selYear" value="<%=Request("selYear")%>">
		<input type="hidden" name="rdoJyoken" value="<%=Request("rdoJyoken")%>">
		<input type="hidden" name="hidSum" value="<%=aplngGoukei%>">
		<input type="hidden" name="selGyotai" value="<%=agintGyotaiCD%>">
		<input type="hidden" name="hidZenTou" value="<%=agintZenToujitu%>">
		<input type="hidden" name="hidZenZen" value="<%=agintZenZenjitu%>">
	</form>
	<center><input type="button" value="前年情報をCOPY" style="WIDTH: 130px" id="copy" name="btnCopy" 
				onclick="afPreCopy();"></center>
</body>
</html>

<%
End sub

function afDataTouroku
'************************************************************************
'*  関数名　　: afDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: 更新登録
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/11/07 Ver 1.0.0 版数を001とする  by 宮城
'************************************************************************
Dim apintidx
Dim apintindex
Dim apintFLG
Dim aglngkoushin()
Dim apstrDateNM

	afDataTouroku = false

	redim preserve aglngkoushin(6,1)
	'データ取得
	for apintidx = 0 to 6
		aglngkoushin(apintidx,0) = request("hiduriageT" & apintidx & "")		'売上数
		aglngkoushin(apintidx,1) = request("hidhirituT" & apintidx & "")		'構成比	
	next
	agintToujitu = request("selToujitu")		'祝祭日当日
	agintZenjitu = request("selZenjitu")		'祝祭日前日
	
	agstrsql = "select 企業CD from  M_曜日別売上比率 where 企業CD = " & Session("wk_ComCD") & " AND " & _
			   "業態CD = " & agintGyotaiCD & " AND 年度 = '" & agstrNengetu & "'"
	'検索データの取得
	select case cfMkArraySearchData(agstrsql,agvalDataCnt,agvalDataTbl,True)
	case SQL_NG			'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE	'該当データ無し
		apintFLG = 0
	case else
		apintFLG = 1
	end select
	
	'データベース接続
	call cfConnectDatabase
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans		
	
	if apintFLG = 0 then		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆新規登録時
		agstrsql = "INSERT INTO M_曜日別売上比率 (企業CD,業態CD,年度,曜日客数1,曜日客数2,曜日客数3,曜日客数4," & _
				   "曜日客数5,曜日客数6,曜日客数7,曜日客数比率1,曜日客数比率2,曜日客数比率3,曜日客数比率4,曜日客数比率5," & _
				   "曜日客数比率6,曜日客数比率7,曜日金額1,曜日金額2,曜日金額3,曜日金額4,曜日金額5,曜日金額6,曜日金額7," & _
				   "曜日金額比率1,曜日金額比率2,曜日金額比率3,曜日金額比率4,曜日金額比率5,曜日金額比率6,曜日金額比率7," & _
				   "祝祭当日計算ﾌﾗｸﾞ,祝祭前日計算ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付) " & _
				   "VALUES (" & Session("wk_ComCD") & "," & agintGyotaiCD & "," & agstrNengetu & ","
		if agintJyouken = "1" then
			agstrsql = agstrsql & "0,0,0,0,0,0,0,0.00,0.00,0.00,0.00,0.00,0.00,0.00,"
			for apintindex = 0 to 1
				for apintidx = 0 to 6
					agstrsql = agstrsql & "" & aglngkoushin(apintidx,apintindex) & ","
				next
			next
		else
			for apintindex = 0 to 1
				for apintidx = 0 to 6
					agstrsql = agstrsql & "" & aglngkoushin(apintidx,apintindex) & ","
				next
			next
			agstrsql = agstrsql & "0,0,0,0,0,0,0,0.00,0.00,0.00,0.00,0.00,0.00,0.00,"
		end if
		agstrsql = agstrsql & "" & agintToujitu & "," & agintZenjitu & ",'" & agstrSessionID & "','" & agstrSysDate & "')"
	
		select case cfExecSql(agstrSQL)
		case false
			'エラー
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans	
			agintError = 99
		case true
			'ｺﾐｯﾄ
			objConn.CommitTrans		
			afDataTouroku = true
		end select
	else						'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆更新登録時
		if agintJyouken = "1" then
			apstrDateNM = "曜日金額"
		else
			apstrDateNM = "曜日客数"
		end if
		
		agstrsql = "UPDATE M_曜日別売上比率 SET "
		for apintidx = 0 to 6
			agstrsql = agstrsql & "" & apstrDateNM & "" & cint(apintidx)+1 & " = " & aglngkoushin(apintidx,0) & ","
		next
		for apintidx = 0 to 6
			agstrsql = agstrsql & "" & apstrDateNM & "比率" & cint(apintidx)+1 & " = " & aglngkoushin(apintidx,1) & ","
		next
		agstrsql = agstrsql & "祝祭当日計算ﾌﾗｸﾞ = " & agintToujitu & ",祝祭前日計算ﾌﾗｸﾞ = " & agintZenjitu & "," & _
				  "ﾕｰｻﾞID = '" & agstrSessionID & "',更新日付 = '" & agstrSysDate & "' " & _
			      "WHERE 企業CD = " & Session("wk_ComCD") & " AND " & _
			      "業態CD = " & agintGyotaiCD & " AND " & _
			      "年度 = " & agstrNengetu & ""
			      
		select case cfExecSql(agstrSQL)
		case false
			'エラー
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans	
			agintError = 99
		case true
			'ｺﾐｯﾄ
			objConn.CommitTrans		
			afDataTouroku = true
		end select
	end if
		
	'データベース接続解除
	call cfCloseDatabase
		
end function
function afGetYoubiNM(Youbicd,YoubiNM)
'************************************************************************
'*  関数名　　: afGetYOubiNM() 
'*  版数　　　: 001
'*  機能概要　: 曜日名作成
'*  引数　　　: Youbicd;曜日区分
'*  戻り値　　: YoubiNM;曜日名
'*  備考　　　:
'*  更新履歴　: 2001/11/07 Ver 1.0.0 版数を001とする  by 宮城
'************************************************************************
	select case Youbicd
	case 1
		YoubiNM = "日曜日"
	case 2
		YoubiNM = "月曜日"
	case 3
		YoubiNM = "火曜日"
	case 4
		YoubiNM = "水曜日"
	case 5
		YoubiNM = "木曜日"
	case 6
		YoubiNM = "金曜日"
	case 7
		YoubiNM = "土曜日"
	end select
end function

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/07 Ver 1.0.0 版数を001とする  by 宮城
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
	<body onload = "CommandRedrawNOT();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center"><center><font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	</html>
<%End sub%>

