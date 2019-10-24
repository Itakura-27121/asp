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
	/* 小計原価 */
	cfFormatNumber(frmMeisai.hidSyokeiGenka,13);
	idSyokeiGenka.innerText=frmMeisai.hidSyokeiGenka.value;
	/* 小計 */
	cfFormatNumber(frmMeisai.hidSyokei,13);
	idSyokei.innerText=frmMeisai.hidSyokei.value;
	/* 合計原価 */
	frmMeisai.hidGokeiGenka.value=Number(cfChgStrToNum(frmMeisai.hidSyokeiGenka.value))+Number(cfChgStrToNum(frmMeisai.hidSyokei.value));
	cfFormatNumber(frmMeisai.hidGokeiGenka,13);
	idGokeiGenka.innerText=frmMeisai.hidGokeiGenka.value;
}

function afCanmaFormat(xTexNm,xLCnt,xFildNm,xKbn)
{	
	var v_Kingaku;
	var v_Koumoku;
	var v_Ketasu;
	var v_Syosu;
	
	if(xKbn==0){
		v_Ketasu=5;
		v_Syosu=1;
	}else{
		v_Ketasu=10;
		v_Syosu=0;
	}
	
	if (frmMeisai.elements[xTexNm][xLCnt].value == ''){frmMeisai.elements[xTexNm][xLCnt].value = 0;}
	cfFormatNumber(frmMeisai.elements[xTexNm][xLCnt],v_Ketasu,v_Syosu,1,false);
	
	v_Koumoku=Number(cfChgStrToNum(frmMeisai.elements[xTexNm][xLCnt].value))
	v_Kingaku=Number(cfChgStrToNum(frmMeisai.elements[xFildNm].value))-Number(cfChgStrToNum(frmMeisai.hidYobi.value))+v_Koumoku;
	frmMeisai.elements[xFildNm].value=v_Kingaku;

	agSagakuDisp();

}

//(料率)チェック
function afChkNum(apCtlNm,aglngKeta)
{
	if (csFuncIsNumeric2(apCtlNm,aglngKeta,1)==false){return false;}
//	if (cfChgStrToNum(apCtlNm.value)==null){alert("正しい数値を入力してください");apCtlNm.focus();return false;}
	if (cfChgStrToNum(apCtlNm.value)>cfChgStrToNum(aglngKeta)){alert(aglngKeta+"以上の入力はできません");apCtlNm.focus();return false;}
	if (csFuncToHankaku(apCtlNm)==false){return false;}
	if (cfChgStrToNum(apCtlNm.value)<0){alert("0以上を入力して下さい");apCtlNm.focus();return false;}
}


function afInputCheck()
{
	var jIdx;
	var v_Koumoku;
	
	/*左側６個*/
	for(jIdx=0;jIdx<6;jIdx++){
		if(jIdx==0||jIdx==1){
			if (cfFormatNumber(frmMeisai.elements.LeftEtc[jIdx],3,1,1)==false){alert("正しい数値を入力してください");return false;}
		//	if (afChkNum(frmMeisai.elements.LeftEtc[jIdx],'999.9')==false){return false};		//料率チェック
		}else{
			if(jIdx==2||jIdx==3){
				if (cfFormatNumber(frmMeisai.elements.LeftEtc[jIdx],4,1,1)==false){alert("正しい数値を入力してください");return false;}
				//if (afChkNum(frmMeisai.elements.LeftEtc[jIdx],'9,999.9')==false){return false};	//料率チェック
			}else{
				if (cfFormatNumber(frmMeisai.elements.LeftEtc[jIdx],5,1,1)==false){alert("正しい数値を入力してください");return false;}
				//if (afChkNum(frmMeisai.elements.LeftEtc[jIdx],'99,999.9')==false){return false};//料率チェック
			}
		}
				
		frmMeisai.elements.hidLeftEtc[jIdx].value=cfChgStrToNum(frmMeisai.elements.LeftEtc[jIdx].value)

	}

	/*原価３個*/
	for(jIdx=0;jIdx<3;jIdx++){
		if (cfFormatNumber(frmMeisai.elements.Left[jIdx],8,0,1)==false){alert("正しい数値を入力してください");return false;}
		if (frmMeisai.elements.Left[jIdx].value>9999999999){alert("10桁以上の入力はできません");frmMeisai.elements.Left[jIdx].focus();return false;}
		if (csFuncToHankaku(frmMeisai.elements.Left[jIdx])==false){return false;}
		if (afPluschk(frmMeisai.elements.Left[jIdx])==false){return false;}
		v_Koumoku=Number(cfChgStrToNum(frmMeisai.elements.Left[jIdx].value))
		frmMeisai.elements.hidLeft[jIdx].value=v_Koumoku;
	}

	/*項目１～９*/
	for(jIdx=0;jIdx<9;jIdx++){
		if (cfFormatNumber(frmMeisai.elements.Right[jIdx],8,0,1)==false){alert("正しい数値を入力してください");return false;}
		if (frmMeisai.elements.Right[jIdx].value>9999999999){alert("10桁以上の入力はできません");frmMeisai.elements.Right[jIdx].focus();return false;}
		if (csFuncToHankaku(frmMeisai.elements.Right[jIdx])==false){return false;}
		if (afPluschk(frmMeisai.elements.Right[jIdx])==false){return false;}
		v_Koumoku=Number(cfChgStrToNum(frmMeisai.elements.Right[jIdx].value))
		frmMeisai.elements.hidRight[jIdx].value=v_Koumoku;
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

Dim agMoEtcKei					'その他項目計
Dim agMoSyokeiGenka				'小計原価
Dim agMoSyokei					'小計
Dim agMoGokeiGenka				'合計原価

Dim KyakuYosoku					'客数予測
Dim UriageYosoku				'売上予測
Dim UriageYosan					'売上予算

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
	Dim apintFhase
	
	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	apintFhase = request("hidPhase")

	aglngKigyoCd = session("wk_comcd")	'企業CD
	agintTenpo = request("selTenpo")	'店舗CD
	agstrDate = request("Taisyo_Year") & "/" & Request("Taisyo_Month") & "/" & request("Taisyo_Day")'売上日

	if not(cfConnectDatabase) then  'データベース接続
		call asDisplayMsg(99)		'接続エラー
		exit sub
	end if
	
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

function YosokuGet
'************************************************************************
'*  関数名　　: function YosokuGet() 
'*  版数　　　: 001
'*  機能概要　: 検索＆格納処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 新規作成         by 元野
'************************************************************************

	YosokuGet=false
	
	'SQL文作成(A_日別売上予測F)
	agstrSql = " SELECT 客数,金額 FROM A_日別売上予測F"
	agstrSql = agstrSql & " WHERE 企業CD=" & aglngKigyoCd 
	agstrSql = agstrSql & "   AND 店舗CD=" & agintTenpo 
	agstrSql = agstrSql & "   AND 売上日='" & agstrDate & "'"

	'検索データの取得
	select case cfMkArraySearchData(agstrSql,apvalTblCnt,agvalTblData,false)
	case SQL_NG	'エラー
		asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE	'検索データ無し
		KyakuYosoku=0
		UriageYosoku=0
	case else
		KyakuYosoku=agvalTblData(0,0)
		UriageYosoku=agvalTblData(1,0)
	end select	
	

	'SQL文作成(A_日別売上予算F)
	agstrSql = " SELECT 金額 FROM A_日別売上予算F"
	agstrSql = agstrSql & " WHERE 企業CD=" & aglngKigyoCd 
	agstrSql = agstrSql & "   AND 店舗CD=" & agintTenpo 
	agstrSql = agstrSql & "   AND 売上日='" & agstrDate & "'"

	'検索データの取得
	select case cfMkArraySearchData(agstrSql,apvalTblCnt,agvalTblData,false)
	case SQL_NG	'エラー
		asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE	'検索データ無し
		UriageYosan=0
	case else
		UriageYosan=agvalTblData(0,0)
	end select	
	

	YosokuGet = true
	
end function

function KoumokuNmGet
'************************************************************************
'*  関数名　　: function KoumokuNmGet() 
'*  版数　　　: 001
'*  機能概要　: 項目取得処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　: 店舗優先 店舗データが無い場合は企業データを取得
'*  更新履歴　: 2005/04/05 Ver 001 新規作成         by 元野
'*  更新履歴　: 2005/11/11 Ver 002 業態対応         by 山村
'************************************************************************
	Dim xIdx
	Dim xLoopIdx
	
	KoumokuNmGet=false
	
'	For xLoopIdx=0 To 1
		'SQL文作成(A_日別売上予測F)
		agstrSql = " SELECT "
		For xIdx=1 To 9
			agstrSql = agstrSql & " 項目名" & xIdx
			if xIdx <> 9 then
				agstrSql = agstrSql & ","
			end if
		Next
		agstrSql = agstrSql & " FROM M_FFF業績項目"
		agstrSql = agstrSql & " RIGHT JOIN M_店舗"
		agstrSql = agstrSql & "   ON M_FFF業績項目.企業CD=M_店舗.企業CD"
		agstrSql = agstrSql & "  AND (M_FFF業績項目.業態CD=M_店舗.業態CD"
		agstrSql = agstrSql & "       OR M_FFF業績項目.店舗CD=M_店舗.店舗CD"
		agstrSql = agstrSql & "       OR (M_FFF業績項目.店舗CD=0"
		agstrSql = agstrSql & "           AND M_FFF業績項目.業態CD=0))"
		agstrSql = agstrSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd 
'		if xLoopIdx=0 then
			agstrSql = agstrSql & "   AND M_店舗.店舗CD=" & agintTenpo 
'		else
'			agstrSql = agstrSql & "   AND 店舗CD=0"
'		end if
		agstrSql = agstrSql & " ORDER BY M_FFF業績項目.店舗CD DESC, M_FFF業績項目.業態CD DESC"
		'検索データの取得
		select case cfMkArraySearchData(agstrSql,apvalNameCnt,agvalNameData,false)
		case SQL_NG	'エラー
			asMessageHTML(SQL_NG)
			exit function
		case SQL_DATA_NONE	'検索データ無し
			if xLoopIdx=1 then
				Redim agvalNameData(9,0)
			end if
		case else
'			if xLoopIdx=0 then
'				exit for
'			end if
		end select	
'	Next
	
	KoumokuNmGet = true
	
end function

function Kensaku
'************************************************************************
'*  関数名　　: function Kensaku() 
'*  版数　　　: 001
'*  機能概要　: 検索＆格納処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 新規作成         by 元野
'************************************************************************
	Dim xIntIdx
	Dim apStrTable()				
	Dim apStrTableCnt					
	
	Kensaku=false
	
	'予測金額取得
	if Not(YosokuGet) then exit function

	'項目名取得
	if Not(KoumokuNmGet) then exit function

	'SQL文作成(A_日別業績F)
	agstrSql = " SELECT A_日別業績F.企業CD,"
	agstrSql = agstrSql & " A_日別業績F.店舗CD,"
	agstrSql = agstrSql & " A_日別業績F.売上日,"
	agstrSql = agstrSql & " A_日別業績F.提供率_17時以前,"
	agstrSql = agstrSql & " A_日別業績F.提供率_17時以降,"
	agstrSql = agstrSql & " A_日別業績F.ｶﾞｽ,"
	agstrSql = agstrSql & " A_日別業績F.水道,"
	agstrSql = agstrSql & " A_日別業績F.電気_100V,"
	agstrSql = agstrSql & " A_日別業績F.電気_200V,"
	agstrSql = agstrSql & " A_日別業績F.原体原価,"
	agstrSql = agstrSql & " A_日別業績F.ｽﾀﾝﾊﾞｲ原価,"
	agstrSql = agstrSql & " A_日別業績F.商品原価,"
	agstrSql = agstrSql & " A_日別業績F.項目1,"
	agstrSql = agstrSql & " A_日別業績F.項目2,"
	agstrSql = agstrSql & " A_日別業績F.項目3,"
	agstrSql = agstrSql & " A_日別業績F.項目4,"
	agstrSql = agstrSql & " A_日別業績F.項目5,"
	agstrSql = agstrSql & " A_日別業績F.項目6,"
	agstrSql = agstrSql & " A_日別業績F.項目7,"
	agstrSql = agstrSql & " A_日別業績F.項目8,"
	agstrSql = agstrSql & " A_日別業績F.項目9"
	agstrSql = agstrSql & "  FROM A_日別業績F"
	agstrSql = agstrSql & " WHERE A_日別業績F.企業CD=" & aglngKigyoCd 
	agstrSql = agstrSql & "   AND A_日別業績F.店舗CD=" & agintTenpo 
	agstrSql = agstrSql & "   AND A_日別業績F.売上日='" & agstrDate & "'"

	'検索データの取得
	select case cfMkArraySearchData(agstrSql,apvalTblCnt,agvalTblData,false)
	case SQL_NG
	'エラー
		asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
		Redim agvalTblData(20,0)
	end select	
	
	Kensaku = true
	
end function

function FncKoushin()
'************************************************************************
'*  関数名　　: FncKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新/追加
'*  引数　　　: 無し
'*  戻り値　　: False:エラー True:正常
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim xSql
Dim xSysDate
Dim xInt
Dim xLeftEtc
Dim xLeft
Dim xRight

	FncKoushin = false
	
	xSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	'DELETE(A_日別業績F)
	xSql = " DELETE FROM A_日別業績F"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & " AND 店舗CD=" & agintTenpo
	xSql = xSql & " AND 売上日='" & agstrDate & "'"
   
	objConn.execute xSql
	
	if err<>0 then
		objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		call asMessageHTML(99)
		exit function
	end if
	
	xLeftEtc = Split(Request("hidLeftEtc"),",")
	xLeft = Split(Request("hidLeft"),",")
	xRight = Split(Request("hidRight"),",")

	'INSERT(A_日別業績F)
	xSql = " INSERT INTO A_日別業績F"
	xSql = xSql & " (企業CD,"
	xSql = xSql & " 店舗CD,"
	xSql = xSql & " 売上日,"
	xSql = xSql & " 提供率_17時以前,"
	xSql = xSql & " 提供率_17時以降,"
	xSql = xSql & " ｶﾞｽ,"
	xSql = xSql & " 水道,"
	xSql = xSql & " 電気_100V,"
	xSql = xSql & " 電気_200V,"
	xSql = xSql & " 原体原価,"
	xSql = xSql & " ｽﾀﾝﾊﾞｲ原価,"
	xSql = xSql & " 商品原価,"
	For xInt = 1 To 9
		xSql = xSql & "項目" & xInt & ","
	Next			
	xSql = xSql & " ﾕｰｻﾞID,更新日付)" 
	xSql = xSql & " VALUES ("
	xSql = xSql & aglngKigyoCd & ","
	xSql = xSql & agintTenpo & ","
	xSql = xSql & "'" & agstrDate & "',"
	For xInt = 0 To 5
		xSql = xSql & Trim(xLeftEtc(xInt)) & ","
	Next
	For xInt = 0 To 2
		xSql = xSql & Trim(xLeft(xInt)) & ","
	Next
	For xInt = 0 To 8
		xSql = xSql & Trim(xRight(xInt)) & ","
	Next
	xSql = xSql & "'" & Session("LogonID") & "'"
	xSql = xSql & ",'" & xSysDate & "')"
					
	objConn.execute xSql
	
	if err<>0 then
		objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		call asMessageHTML(99)
		exit function
	end if
	
	FncKoushin = true

end function

function SetHTML
'************************************************************************
'*  関数名　　: function SetHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成(検索結果)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　　	: 2005/04/04 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim xIdx
	
	agMoSyokeiGenka=0
	
%>
<body onload="CommandOK();agSagakuDisp();">
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp?hidPhase=1&amp;hidstart=<%=request("hidstart")%>&amp;nextjyoken=<%=request("nextjyoken")%>">
	<table ALIGN="center" VALIGN="top" WIDTH="750px" BORDER="0" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
	<tr><td  valign="top" WIDTH="50%" >
		<table ALIGN="center" VALIGN="top" WIDTH="80%" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">客数予測</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap><%=FormatNumber(KyakuYosoku,0)%></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>名</td>
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">売上予測</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap><%=FormatNumber(UriageYosoku,0)%></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>円</td>
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">売上予算</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap><%=FormatNumber(UriageYosan,0)%></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>円</td>
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">提供率(～17時)</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
						<input type="text" name="LeftEtc" style="text-align:right;width:100%" maxlength="5"
						    value="<%=FormatNumber(cfSetZero(agvalTblData(3,0)),1)%>"
							onchange="afCanmaFormat('LeftEtc',0,'hidEtcKei',0);"></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>％</td>
					<input type="hidden" name="hidLeftEtc">
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">提供率(17時～)</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
						<input type="text" name="LeftEtc" style="text-align:right;width:100%" maxlength="5"
						    value="<%=FormatNumber(cfSetZero(agvalTblData(4,0)),1)%>"
							onchange="afCanmaFormat('LeftEtc',1,'hidEtcKei',0);"></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>％</td>
					<input type="hidden" name="hidLeftEtc">
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">ｶﾞｽ</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
						<input type="text" name="LeftEtc" style="text-align:right;width:100%" maxlength="6"
						    value="<%=FormatNumber(cfSetZero(agvalTblData(5,0)),1)%>"
							onchange="afCanmaFormat('LeftEtc',2,'hidEtcKei',0);"></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>ｍ</td>
					<input type="hidden" name="hidLeftEtc">
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">水道</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
						<input type="text" name="LeftEtc" style="text-align:right;width:100%" maxlength="6"
						    value="<%=FormatNumber(cfSetZero(agvalTblData(6,0)),1)%>"
							onchange="afCanmaFormat('LeftEtc',3,'hidEtcKei',0);"></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>ｍ</td>
					<input type="hidden" name="hidLeftEtc">
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">電気(100V)</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
						<input type="text" name="LeftEtc" style="text-align:right;width:100%" maxlength="7"
						    value="<%=FormatNumber(cfSetZero(agvalTblData(7,0)),1)%>"
							onchange="afCanmaFormat('LeftEtc',4,'hidEtcKei',0);"></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>ｋｗ</td>
					<input type="hidden" name="hidLeftEtc">
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">電気(200V)</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
						<input type="text" name="LeftEtc" style="text-align:right;width:100%" maxlength="7"
						    value="<%=FormatNumber(cfSetZero(agvalTblData(8,0)),1)%>"
							onchange="afCanmaFormat('LeftEtc',5,'hidEtcKei',0);"></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>ｋｗ</td>
					<input type="hidden" name="hidLeftEtc">
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">原体原価</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
						<input type="text" name="Left" style="text-align:right;width:100%" maxlength="10"
						    value="<%=FormatNumber(cfSetZero(agvalTblData(9,0)),0)%>"
							onfocus="frmMeisai.hidYobi.value=this.value;" 
							onchange="afCanmaFormat('Left',0,'hidSyokeiGenka',1);"></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>円</td>
					<%agMoSyokeiGenka=agMoSyokeiGenka+Ccur(cfSetZero(agvalTblData(9,0)))%>
					<input type="hidden" name="hidLeft">
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">ｽﾀﾝﾊﾞｲ原価</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
						<input type="text" name="Left" style="text-align:right;width:100%" maxlength="10"
						    value="<%=FormatNumber(cfSetZero(agvalTblData(10,0)),0)%>"
							onfocus="frmMeisai.hidYobi.value=this.value;" 
							onchange="afCanmaFormat('Left',1,'hidSyokeiGenka',1);"></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>円</td>
					<%agMoSyokeiGenka=agMoSyokeiGenka+Ccur(cfSetZero(agvalTblData(10,0)))%>
					<input type="hidden" name="hidLeft">
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">商品原価</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
						<input type="text" name="Left" style="text-align:right;width:100%" maxlength="10"
						    value="<%=FormatNumber(cfSetZero(agvalTblData(11,0)),0)%>"
							onfocus="frmMeisai.hidYobi.value=this.value;" 
							onchange="afCanmaFormat('Left',2,'hidSyokeiGenka',1);"></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>円</td>
					<%agMoSyokeiGenka=agMoSyokeiGenka+Ccur(cfSetZero(agvalTblData(11,0)))%>
					<input type="hidden" name="hidLeft">
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">小計原価</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
						<label id="idSyokeiGenka"></label></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>円</td>
				</table>
			</td>
		</tr>
	</table>
	<td valign="top">
		<table  ALIGN="center" VALIGN="top" WIDTH="80%" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
<%
		For xIdx=1 To 9
%>
			<tr height="24px">
				<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white"><%=cfSetSpace(agvalNameData(xIdx-1,0))%></font></td>
				<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
						<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
							<input type="text" name="Right" style="text-align:right;width:100%" maxlength="10"
						    value="<%=FormatNumber(cfSetZero(agvalTblData(11+xIdx,0)),0)%>"
							onfocus="frmMeisai.hidYobi.value=this.value;" 
							onchange="afCanmaFormat('Right','<%=xIdx-1%>','hidSyokei',1);"></td>
						<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>円</td>
						<%agMoSyokei=agMoSyokei+Ccur(cfSetZero(agvalTblData(11+xIdx,0)))%>					
						<input type="hidden" name="hidRight">
					</table>
				</td>
			</tr>
<%
		Next
%>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">小計</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
						<label id="idSyokei"></label></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>円</td>
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">合計原価</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap>
						<label id="idGokeiGenka"></label></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>円</td>
				</table>
			</td>
		</tr>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">&nbsp</font></td>
			<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="85%" nowrap></td>
					<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>&nbsp</td>
				</table>
			</td>
		</tr>
	</table>
		<input type="hidden" name="hidYobi">
		<input type="hidden" name="hidEtcKei" value="<%=agMoEtcKei%>">
		<input type="hidden" name="hidSyokeiGenka" value="<%=agMoSyokeiGenka%>">
		<input type="hidden" name="hidSyokei" value="<%=agMoSyokei%>">
		<input type="hidden" name="hidGokeiGenka" value="<%=agMoGokeiGenka%>">
		<input type="hidden" name="selTenpo" value="<% = agintTenpo %>">
		<input type="hidden" name="Taisyo_Year" value="<% = request("Taisyo_Year") %>">
		<input type="hidden" name="Taisyo_Month" value="<% = Request("Taisyo_Month") %>">
		<input type="hidden" name="Taisyo_Day" value="<% = request("Taisyo_Day") %>">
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
			apstrMsg = "この店舗では使用できません"
		case 5
			apstrMsg = "日報入力を先に行って下さい"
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

