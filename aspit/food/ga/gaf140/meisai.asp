<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : meisai.asp
'*  ?A???@?@?@?@?@: 002
'*  ?@?\?T?v?@?@?@: ?e?A?H?T?P???}?X?^?I???×?a?E?d?i?￢
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/05/08 Ver 001 ?A???d001?A?・?e  by ?c??
'*  更新履歴　: 2007/03/08 Ver 7.3.8 項目「客数」の追加 by 飯塚
'*  更新履歴　: 2009/10/16 Ver 9.10.16	入力制御対応	by Seike
'*            : 2009/10/26 Rev 9.10.26 入力可能時刻による制御を追加 by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

<%
	call csFuncIsBlank
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric
%>
/////////////////////////
function afGoukei(xindex,xFlg)
/////////////////////////
{
//xFlg・・・0:組数、1:客数

	//合計の計算
	if (xFlg == 0){
		if (document.frmMeisai.hidGyoCnt.value==1){
			var xObject = document.frmMeisai.txtKumisuu;
			var xPvalue = document.frmMeisai.hidKumisuu.value;
		}else{
			var xObject = document.frmMeisai.txtKumisuu(xindex);
			var xPvalue = document.frmMeisai.hidKumisuu(xindex).value;
		}
		var xGoukei = document.frmMeisai.hidGoukei.value;
	}else{
		if (document.frmMeisai.hidGyoCnt.value==1){
			var xObject = document.frmMeisai.txtKyakusuu;
			var xPvalue = document.frmMeisai.hidKyakusuu.value;
		}else{
			var xObject = document.frmMeisai.txtKyakusuu(xindex);
			var xPvalue = document.frmMeisai.hidKyakusuu(xindex).value;
		}
		var xGoukei = document.frmMeisai.hidGoukei2.value;
	}
	var xValue = xObject.value;
	var xLen;
	var xMozi;
	var xv;
		
	if (xObject.value == ''){xObject.value = 0;}
	if (csFuncToHankaku(xObject)==false){return false;}
	xLen = xValue.lastIndexOf(",",xValue.length);
	if ((xLen>0)==true){
		xv = xValue.split(",");
		xMozi = xv[0];
		for (var i=1; i < xv.length; i++){
			xMozi = xMozi + xv[i];}
		xObject.value = xMozi;
						}
	//数値ではない場合、計算できないので以下処理をしない(関数を抜ける)
	if(isNaN(xObject.value)){return;}
	
	xGoukei = eval(xGoukei) - eval(xPvalue);
		
	xGoukei = eval(xGoukei) + eval(xObject.value); 
	
	if (xFlg == 0){
		if (document.frmMeisai.hidGyoCnt.value==1){
			document.frmMeisai.hidKumisuu.value = xObject.value;				    //予算(隠し)
		}else{
			document.frmMeisai.hidKumisuu(xindex).value = xObject.value;			//予算(隠し)
		}
		xObject.value = afCanma(xObject.value);										//予算(カンマ編集)
		document.frmMeisai.hidGoukei.value = xGoukei;								//合計値(隠し)
		midGoukei.innerHTML = afCanma(xGoukei);                                     //合計/組数
	}else{
		if (document.frmMeisai.hidGyoCnt.value==1){
			document.frmMeisai.hidKyakusuu.value = xObject.value;			        //予算(隠し)
		}else{
			document.frmMeisai.hidKyakusuu(xindex).value = xObject.value;			//予算(隠し)
		}
		xObject.value = afCanma(xObject.value);										//予算(カンマ編集)
		document.frmMeisai.hidGoukei2.value = xGoukei;								//合計値(隠し)
		midGoukei2.innerHTML = afCanma(xGoukei);                                    //合計/客数
	}
		
	return true;
}
//■Rev9.10.13■
/////////////////////////
function afLabelGoukei(xindex,xFlg)
/////////////////////////
{
//xFlg・・・0:組数、1:客数
	var xGoukei
	//合計の計算
		xGoukei = document.frmMeisai.hidGoukei.value;
		midGoukei.innerHTML = afCanma(xGoukei);
		xGoukei = document.frmMeisai.hidGoukei2.value;
		midGoukei2.innerHTML = afCanma(xGoukei);
		
	return true;
}
//■by Seike■

//数値チェック
function afChkNumber(apCtlNm,aglngKeta,aglngKeta1,aglngKeta2)
{
	csFuncToHankaku(apCtlNm);															//全角⇒半角
	if (aglngKeta1==0){
		if (csFuncIsNumeric(apCtlNm)==false){return false};								//数値チェック
	}else{
		if (csFuncIsNumeric2(apCtlNm,aglngKeta,aglngKeta1)==false){return false};		//数値チェック
	}
	if (csFuncChkLength(apCtlNm,aglngKeta2)==false){return false};						//桁数チェック
	
}
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>";
}
//フォーカスセット
function afSet_Focus()
{
	if (document.frmMeisai.hidGyoCnt.value==1){
		document.frmMeisai.txtKumisuu.focus();
	}else{
		document.frmMeisai.txtKumisuu[0].focus();
	} 
}
//-------------------------------2001/10/29 miyagi   start ---
//////////////////////
function afCanma(xNum)
//////////////////////
	/* カンマ編集を行う */
	{	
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
//////////////////////////
function afPluschk(xObject)
//////////////////////////
	/* マイナス入力チェック*/
	//メッセージ表示・セットフォーカス
	{
	var xVal = xObject.value;
	if(xVal<0)
	{
		alert("0以上を入力して下さい" + xObject.value);
		//ロックされていない場合のみセットフォーカス
		if(xObject.disabled == false){
			xObject.focus();
		}
		return false;
	}
	}
//---------------------------------------------------  end  ---
-->
</script>
</head>
<%
	
	'******変数宣言******
	Dim agstrSysDateTime	'システム日付(yyyy/mm/dd hh:mm:ss)
	Dim agstrSysDate		'システム日付(yyyy/mm/dd)
	
	Dim aglngKigyoCd		'引継企業CD
	Dim aglngTenpoCd		'引継店舗CD
	Dim aglngDaibunruiCd	'引継大分類CD
	Dim agstrUriageBi		'売上日
	Dim agintKensakuHoukou	'引継検索方向
	Dim agintRcdNumber		'引継表示先頭位置
	Dim agintMode			'引継検索モード
	
	Dim agintGyoCnt			'表示明細行数
	
	Dim agstrTblData()		'日別客層検索結果データ
	Dim agstrKyakusouData()	'客層検索結果データ
	Dim aglngTotalData		'日別客層検索データ総数
	Dim aglngKyakusouTotalData'客層検索データ総数
	Dim agstrResultFlg		'検索結果フラグ
	
	Dim aglngGyosyaMsg		'メッセージ用業者CD
	Dim aglngKigyoMsg		'メッセージ用企業CD
	Dim aglngSyokuzaiMsg	'メッセージ用客層CD
	
	'---ins-sta 2001/11/30 by にしむら
	dim agHiKumisu			'A_日別売上F(組数)
	dim agHiKyakusu			'A_日別売上F(客数)
	dim agvalTblData()		'検索結果データ配列
	dim apvalTblCnt			'検索結果データ
	'---ins-end 2001/11/30
	
	'■Rev9.10.13■
	Dim agTenpokbn			'店舗区分
	Dim agSeigyokbn			'制御区分
	Dim agSeigyoDate		'制御日数
	'■by Seike■
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub


	'******システム日付取得******
	'システム日付(yyyy/mm/dd hh:mm:ss)取得
	agstrSysDateTime=cfSetDatetime()
	
	'システム日付(yyyy/mm/dd)取得
	agstrSysDate=Left(cfSetDatetime(),10)
	
	
	'******引継データ取得******
	'引継企業CD取得
	aglngKigyoCd=Request("hidKigyoCd")
	'表示明細行数
	agintGyoCnt=Request("hidGyoCnt")
	'引継検索モード
	agintMode=Request("hidMode")
	'■Rev9.10.13■
	agTenpokbn=Request("hidTenpokbn")
	'■by Seike■
	
	if Request("hidKoushinFlg")=1 then
	'更新処理
		'引継店舗CD
		aglngTenpoCd=Request("hidtencd")
		'売上日
		agstrUriageBi=Request("hidData")

		if afUpData() = false then exit sub
	end if
	
	if agintMode=0 then
	'明細表示
		'引継店舗CD
		aglngTenpoCd=Request("seltenList")
		'売上日
		agstrUriageBi=Request("Uri_Year") & "/" & Right("00" & Request("Uri_Month"),2) & "/" & Right("00" & Request("Uri_Day"),2)

		if afGetData() = false then exit sub
	end if
	
end sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData()
'*  版数　　　: 001
'*  機能概要　: A_日別客層Fよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/08/23 Ver 001 版数を001とする  by 東嶋
'*  更新履歴　: 2007/03/09 Ver 002 項目「客数」の追加 by 飯塚
'*  更新履歴　: 2009/10/16 Ver 003 入力制御対応	 by Seike
'*            : 2009/10/26 Ver 004 入力可能時刻による制御を追加 by 鈴木
'************************************************************************
	
	afGetData = false
	Dim xintDataCnt
	Dim xarrData()
	Dim apstrDateY
	Dim apstrDateM
	Dim apstrDateD
	Dim agstrDate
	
	apstrDateY = request("Uri_Year")
	apstrDateM = request("Uri_Month")
	apstrDateD = request("Uri_Day")
	agstrDate = apstrDateY & "/" & apstrDateM & "/" & apstrDateD
	
	'■Ver 9.10.16■
	if agTenpokbn="0" then
		xStr =			"	Select	入力制御区分,入力制御日数,入力可能時刻"
		xStr = xStr & "		from	M_企業修正 "
		xStr = xStr & "		Where	企業CD = " & Session("wk_ComCD")
		xStr = xStr & "		And		入力制御区分 = 1"
		Select Case cfMkArraySearchData(xStr, xintDataCnt, xarrData, True)
		case SQL_SUCCESS
			'入力制御設定があり、制御されるべき場合は入力可能としない
			If CInt(xarrData(0, 0)) = 1 Then
				Dim xstrTempTime
				xstrTempTime = Format(DateAdd("d", CInt(xarrData(1,0)), agstrDate),"YYYY/MM/DD") & " " & xarrData(2,0)
				If xstrTempTime  < left(cfSetdatetime(),16) Then
					agSeigyokbn="1"
				End If
			End If
		case SQL_DATA_NONE
		'データ無し処理
			agSeigyokbn="0"
		case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			call asMsgHTML(1)
			exit function
		case SQL_NG
		'エラー時
			call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gaf140")
			call asMsgHTML(99)
			exit function	
		end select
		
	end if
	'■by Seike■
	
	'検索開始レコード位置設定 
	agintKensakuHoukou = Request("hidKensakuHoukou")
	agintRcdNumber = Request("hidRcdNumber")
	aglngKyakusouTotalData = 0
	'SQL文作成
	xStr = "SELECT M_客層.企業CD, M_客層.客層CD, M_客層.客層名称 FROM M_客層 WHERE M_客層.企業CD = " & aglngKigyoCd & " ORDER BY M_客層.企業CD, M_客層.客層CD;"
	agstrResultFlg = cfMkArraySearchData(xStr,aglngKyakusouTotalData,agstrKyakusouData,True)
	select case agstrResultFlg	
	case SQL_DATA_NONE
	'データ無し処理
    	call asMsgHTML(0)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asMsgHTML(1)
		exit function
	case SQL_NG
	'エラー時
		call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gaf140")
		call asMsgHTML(99)
		exit function	
	end select
	
	xStr = "SELECT A_日別客層F.企業CD, A_日別客層F.店舗CD, A_日別客層F.売上日, A_日別客層F.客層CD, A_日別客層F.組数, A_日別客層F.客数"
	xStr = xStr & " FROM A_日別客層F"
    xStr = xStr & " WHERE A_日別客層F.企業CD = " & aglngKigyoCd


	if aglngTenpoCd <> "NOSELECT" then
		xStr = xStr & " AND A_日別客層F.店舗CD = " & aglngTenpoCd
	end if
	xStr = xStr & " and A_日別客層F.売上日 = '" & agstrUriageBi & "';"

	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,True)
	
	select case agstrResultFlg	
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asMsgHTML(1)
		exit function
	case SQL_NG
	'エラー時
		call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gaf140")
		call asMsgHTML(99)
		exit function	
	case else

		'---ins-sta 2001/11/30 by にしむら
		'見出しに日報情報を表示
		call asMakeHedSQL()									'SQL文作成(A_日別売上F)
		
		select case cfMkArraySearchData(xStr,apvalTblCnt,agvalTblData,True)		'検索データの取得
		case SQL_NG			'エラー
			call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gaf140")
			call asMsgHTML(99)
			exit function
		case SQL_SUCCESS
			agHiKumisu	 = agvalTblData(0,0)				'A_日別売上F(組数)
			agHiKyakusu  = agvalTblData(1,0)				'A_日別売上F(客数)
		case else
			agHiKumisu	 = 0				
			agHiKyakusu  = 0					
		end select	
		'---ins-end 2001/11/30 

	'HTML文作成
		call asEditHTML
	end select
	
	afGetData = true
	
end function

sub asMakeHedSQL
'************************************************************************
'*  関数名　　: Sub asMakeHedSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文作成処理(A_日別売上F)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/30 Ver 001 版数を001とする  by にしむら
'************************************************************************
	xStr = "SELECT 組数,客数" _
			 & " FROM A_日別売上F" _ 
			 & " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD =" & aglngTenpoCd _
			 & " AND 売上日='" & agstrUriageBi & "';"
end sub

%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/23  Ver 001 版数を001とする  by 東嶋
'*  更新履歴  : 2001/10/29  Ver 002	by miyagi 表示項目追加(客層ｺｰﾄﾞ)
'*  更新履歴　: 2007/03/08  Ver 7.3.8 項目「客数」の追加
'*                                    別フレームからLayerに変更 by 飯塚
'************************************************************************
	Dim apintIdx		'ループカウンタ
	Dim apintIdxs		'ループカウンタ2
	Dim apintIdxs2		'ループカウンタ2
	Dim apstrColor		'bgcolor
	Dim aplngGoukei
	Dim aplngGoukei2
	
	'HTML文作成
	apintIdx = 0
	aplngGoukei = 0
	aplngGoukei2 = 0
	%>
	<%'■Rev9.10.13■%>
	<%if agstrResultFlg = SQL_DATA_NONE and agSeigyokbn = "1" then%>
	<body onload="CommandRedrawNone();">
	<%elseif agSeigyokbn = "1" then%>
	<body onload="CommandRedrawNone();afLabelGoukei(0,0);afLabelGoukei(0,1);">
	<%else%>
	<body onload="CommandRedrawOK();afGoukei(0,0);afGoukei(0,1);afSet_Focus();">
	<%end if%>
	<%'■by Seike■%>
	<form action="meisai.asp?hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<table align="center" width="520px" border="0" height="100%" CELLSPACING="0" CELLPADDING="0" >
	<tr height="45px" width="500px"><td>
		<table ALIGN="left"  VALIGN="top" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			<tr height="15px" width="460px">
				<td width="260px" colspan="2" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>&nbsp;</td>
				<td width="100px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">組数</font></td>
				<td width="100px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">客数</font></td>
			</tr>
			<tr height="15px" width="460px">
				<td align="right" colspan="2" height="15px" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">売上日報&nbsp;</font></td>
				<td align="right" height="15px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><% = FormatNumber(agHiKumisu,0,,-1) %></td>
				<td align="right" height="15px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><% = FormatNumber(agHiKyakusu,0,,-1) %></td>
			</tr>
			<tr align="right" height="15px" width="460px">
				<td width="60px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
					<label style="width:60px;"><font color="white">客層ｺｰﾄﾞ</font></label>
				</td>
				<td width="200px"  align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
					<label style="width:200px;"><font color="white">客層名称</font></label>
				</td>
				<td width="100px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
					<%'■Rev9.10.13■%>
					<%'■組数合計■%>
					<%if agstrResultFlg = SQL_DATA_NONE and agSeigyokbn = "1" then%>
					<label style="width:100px;height:10px;text-align:middle" align="right" >0</label>
					<%else%>
					<label style="width:100px;height:10px;text-align:middle" align="right" id="midGoukei"></label>
					<%end if%>
					<%'■by Seike■%>
				</td>
				<td width="100px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
					<%'■Rev9.10.13■%>
					<%'■客層合計■%>
					<%if agstrResultFlg = SQL_DATA_NONE and agSeigyokbn = "1" then%>
					<label style="width:100px;height:10px;text-align:middle" align="right">0</label>
					<%else%>
					<label style="width:100px;height:10px;text-align:middle" align="right" id="midGoukei2"></label>
					<%end if%>
					<%'■by Seike■%>
				</td>
			</tr>
		</table>
	</td></tr>
	<tr width="500px"><td>
		<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1;">
		<!--見出し部-->
		<table align="left" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			<!--明細部-->
		<%	Do until apintIdx > ubound(agstrKyakusouData,2)
					apstrColor = SELL_TABLE_FIELD%>
				<tr bgcolor="<% = SELL_TABLE_FIELD %>">
					<td  width="60px" height="10px" rowspan="1" align="right">
						<label style="width:60px;height:10px;" id="hidKyakusou" ><% = agstrKyakusouData(1,apintIdx) %></label>
						<input type=hidden name="hidKyakusouCd" value="<% = agstrKyakusouData(1,apintIdx) %>">
					</td>
					<!--客層名称-->
					<td   width="200px" height="10px" rowspan="1" align="left">
						<label style="width:200px;height:10px;" id="hidKyakusouNM"><% = agstrKyakusouData(2,apintIdx) %></label>
					</td>
					<!--組数-->
					<td  width="100px">
					<%	select case agstrResultFlg
						case SQL_DATA_NONE %>
									<%'■Rev9.10.13■%>
									<%if agSeigyokbn="1" then%>
										<label id="lblKumisuu"style="width:100px;height:10px;text-align:right" align="right" >0</label>
									<%else%>
										<input name="txtKumisuu" onchange="afGoukei(<%=apintIdx%>,0)"maxlength="9" style="width: 100px;height: 20px;text-align:right" value="0"> 
									<%end if%>
									<%'■by Seike■%>
									<input type=hidden name="hidKumisuu" maxlength="9" value="0">
									</td>
					<%	case else
							  apintIdxs = 0%>
							<% do until apintIdxs > ubound(agstrTblData,2)  %>
								<% if clng(agstrKyakusouData(1,apintIdx)) = clng(agstrTblData(3,apintIdxs)) then %>
								<%'■Rev9.10.13■%>
								<%if agSeigyokbn="1" then%>
									<label id="lblKumisuu"style="width:100px;height:10px;text-align:right" align="right" ><% = cfKanmaformat(agstrTblData(4,apintIdxs)) %></label>
								<%else%>
									<input name="txtKumisuu" onchange="afGoukei(<%=apintIdx%>,0)"maxlength="9" value="<% = cfKanmaformat(agstrTblData(4,apintIdxs)) %>"  onfocus="this.focus();" style="width: 100px;height: 20px;text-align:right"> 
								<%end if%>
								<%'■by Seike■%>
									<input type=hidden name="hidKumisuu" maxlength="9" value="<% = agstrTblData(4,apintIdxs) %>"> 
									</td>
									<%
									aplngGoukei = aplngGoukei + ccur(agstrTblData(4,apintIdxs))
									exit do %>
								<% end if %>
							<% apintIdxs = apintIdxs + 1
							   loop %>
								<% if apintIdxs > ubound(agstrTblData,2) then %>
								<%'■Rev9.10.13■%>
								<%if agSeigyokbn="1" then%>
									<label id="lblKumisuu"style="width:100px;height:10px;text-align:right" align="right" >0</label>
								<%else%>
									<input name="txtKumisuu" onchange="afGoukei(<%=apintIdx%>,0)"maxlength="9" style="width: 100px;height: 20px;text-align:right" value="0"> 
								<%end if%>
								<%'■by Seike■%>
									<input type=hidden name="hidKumisuu" maxlength="9" value="0"> 
									</td>
								<% end if
						end select%>
					<!--客数-->
					<td  width="100px">
					<%	select case agstrResultFlg
						case SQL_DATA_NONE %>
									<%'■Rev9.10.13■%>
									<%if agSeigyokbn="1" then%>
										<label id="lblKyakusuu"style="width:100px;height:10px;text-align:right" align="right" >0</label>
									<%else%>
										<input name="txtKyakusuu" onchange="afGoukei(<%=apintIdx%>,1)"maxlength="9" style="width: 100px;height: 20px;text-align:right" value="0">
									<%end if%>
									<%'■by Seike■%>
									<input type=hidden name="hidKyakusuu" maxlength="9" value="0">
									</td>
					<%	case else
							  apintIdxs2 = 0%>
							<% do until apintIdxs2 > ubound(agstrTblData,2)  %>
								<% if clng(agstrKyakusouData(1,apintIdx)) = clng(agstrTblData(3,apintIdxs2)) then %>
									<%'■Rev9.10.13■%>
									<%if agSeigyokbn="1" then%>
										<label id="lblKyakusuu"style="width:100px;height:10px;text-align:right" align="right" ><% = cfKanmaformat(agstrTblData(5,apintIdxs2)) %></label>
									<%else%>
									<input name="txtKyakusuu" onchange="afGoukei(<%=apintIdx%>,1)"maxlength="9" value="<% = cfKanmaformat(agstrTblData(5,apintIdxs2)) %>" style="width: 100px;height: 20px;text-align:right"> 
									<%end if%>
									<%'■by Seike■%>
									<input type=hidden name="hidKyakusuu" maxlength="9" value="<% = agstrTblData(5,apintIdxs2) %>"> 
									</td>
									<%
									aplngGoukei2 = aplngGoukei2 + ccur(agstrTblData(5,apintIdxs2))
									exit do %>
								<% end if %>
							<% apintIdxs2 = apintIdxs2 + 1
							   loop %>
								<% if apintIdxs2 > ubound(agstrTblData,2) then %>
									<%'■Rev9.10.13■%>
									<%if agSeigyokbn="1" then%>
										<label id="lblKyakusuu"style="width:100px;height:10px;text-align:right" align="right" >0</label>
									<%else%>
									<input name="txtKyakusuu" onchange="afGoukei(<%=apintIdx%>,1)"maxlength="9" style="width: 100px;height: 20px;text-align:right" value="0"> 
									<%end if%>
									<%'■by Seike■%>
									<input type=hidden name="hidKyakusuu" maxlength="9" value="0"> 
									</td>
								<% end if
						end select%>	
				</tr>
				<%apintIdx = apintIdx + 1
			Loop
			agintGyoCnt = apintIdx%>
		</table>
	
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidtenCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidDaibunruiCd" value="<% =aglngDaibunruiCd %>">
		<input type="hidden" name="hidNewTankaDate" value="<% = agstrUriageBi %>">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNumber %>">
		<input type="hidden" name="hidGyoCnt" value="<% = agintGyoCnt %>">
		<input type="hidden" name="hidKoushinFlg" value="0">
		<input type="hidden" name="hidMode" value="0">
		<input type="hidden" name="hidMeisaiCnt" value="<% = ubound(agstrKyakusouData,2) %>">
		<input type="hidden" name="hidSysDate" value="<% = agstrSysDate %>">

		<input type="hidden" name="hidstr" value="1">
		<input type="hidden" name="hidstart" value="<%=Request("hidstart")%>">
		<input type="hidden" name="nextjyoken" value="<%=request("nextjyoken")%>">
		<input type="hidden" name="hidGoukei" value="<%=aplngGoukei%>">
		<input type="hidden" name="hidGoukei2" value="<%=aplngGoukei2%>">
	
		</div>
	</td></tr>
	</table>
	</form>
	</body>
	</html>
	
<%
end sub
%>

<%
function afUpData()
'************************************************************************
'*  関数名　　: function afUpData() 
'*  版数　　　: 002
'*  機能概要　: 企業日別客層の更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/23 Ver 001 版数を001とする  by 東嶋
'*          　: 2007/03/09 Ver 7.3.8 項目「客数」の追加 by 飯塚
'*          　: 2007/03/15 Ver 7.3.8 DELETE-INSERTからUPDATEに変更 by 飯塚
'************************************************************************
	Dim apintIdx		'ループカウンタ
	Dim apstrTemp		'新単価開始日格納変数
	Dim xUpdateFlg      'UPDATE or INSERT 判定ﾌﾗｸﾞ
	
	on Error Resume next
	
	afUpData = false
	agintMode = 1
	'データベース接続
	if Not(cfConnectDatabase()) then
		call asDispHTML(99)
		exit function
	end if

	objConn.BeginTrans	'トランザクション開始
					
	for apintIdx=1 to cint(agintGyoCnt)
	
		'UPDATEかINSERTかの判定
		xUpdateFlg = 0
		xStr = "SELECT COUNT(*) FROM A_日別客層F "
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
		xStr = xStr & " AND 店舗CD = " & aglngTenpoCd
		xStr = xStr & " AND 売上日 = '" & agstrUriageBi & "'"
		xStr = xStr & " AND 客層CD = '" & request("hidKyakusouCd")(apintIdx) & "'"
				       
		select case cfGetSearchData(xStr,xUpdateFlg,false)
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asDispHTML(0)
			exit function
		case SQL_NG
		'DBエラー時処理
			call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gaf140")
			call cfCloseDatabase  'データベース接続解除
			call asMsgHTML(3)
			exit function
		end select
		
		if xUpdateFlg > 0 then
			'UPDATE
			xStr = "UPDATE A_日別客層F SET "
			xStr = xStr & " 組数 = " & clng(request("txtKumisuu")(apintIdx))
			xStr = xStr & ",客数 = " & clng(request("txtKyakusuu")(apintIdx))
			xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "'"
			xStr = xStr & ",更新日付 = '" & agstrSysDateTime & "'"
			xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
			xStr = xStr & " AND 店舗CD = " & aglngTenpoCd
			xStr = xStr & " AND 売上日 = '" & agstrUriageBi & "'"
			xStr = xStr & " AND 客層CD = '" & request("hidKyakusouCd")(apintIdx) & "'"
					   
			objConn.execute xStr,aglngKyakusouTotalData

			'ﾛｸﾞ出力
			if ERR.NUMBER<>0 then
				'更新失敗
				call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gaf140")
				agintMode = 99
			end if
		else
			'INSERT
			if (request("txtKumisuu")(apintIdx) <> "" and request("txtKumisuu")(apintIdx) <> "0") or _
			   (request("txtKyakusuu")(apintIdx) <> "" and request("txtKyakusuu")(apintIdx) <> "0") then
					'追加処理テスト
					xStr = "INSERT INTO A_日別客層F (企業CD, 店舗CD, 売上日, 客層CD, 組数, 客数, ﾕｰｻﾞID, 更新日付) "
					xStr = xStr & " values (" & aglngKigyoCd & ", " & aglngTenpoCd & ",'" & agstrUriageBi & "', "
					xStr = xStr & request("hidKyakusouCd")(apintIdx) & ", " & clng(request("txtKumisuu")(apintIdx)) & ", " & clng(request("txtKyakusuu")(apintIdx)) & ", '" 
					xStr = xStr & Session("LogonID") & "','" & agstrSysDateTime & "')"
										
					objConn.execute xStr,aglngKyakusouTotalData

					'ﾛｸﾞ出力
					if ERR.NUMBER<>0 then
						'更新失敗
						call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gaf140")
						agintMode = 99
					end if
			end if
		end if
	

	
	next
		
	afUpData = true
	
	'メッセージ表示
	if agintMode=99 then
		'検索モードが「99」の場合は更新失敗
		objConn.RollbackTrans 'ロールバック
		call cfCloseDatabase  'データベース接続解除
		call asMsgHTML(3)
		exit function
	else
		if agintMode=0 then
			'検索モードが「0」の場合はメッセージ表示無し
			exit function
		else
			'検索モードが「1」の場合はメッセージ表示有り
			call asMsgHTML(4)
		end if
	end if
	
	'コミット
	objConn.CommitTrans
	
	'データベース接続解除
	call cfCloseDatabase

end function

function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: function cfKanmaformat()
'*  版数　　　: 001
'*  機能概要　: カンマ編集(12桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintNum
Dim apintKekka
Dim apintLen
	
	apintNum = xNum
	select case len(apintNum)
	case 1,2,3
		apintKekka = apintNum
	case 6,5,4
		if clng(apintNum) < 0 and len(apintNum) = 4 then     '-対応
			apintKekka = xNum   
		else
		apintLen = len(apintNum) - 3
		apintKekka = left(apintNum,apintLen) & "," & right(apintNum,3)		
		end if		
	case 7,8,9
		if clng(apintNum) < 0 and len(apintNum) = 7 then		'-対応
			apintKekka = left(apintNum,4) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 6
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		end if
	case 10,11,12
		if clng(apintNum) < 0 and len(apintNum) = 10 then		'-対応
			apintLen = len(apintNum) - 6
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 9
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & right(apintNum,3)
		end if
	end select 
	cfKanmaformat = apintKekka
end function

Sub asMsgHTML(apintMsgCd)
'************************************************************************
'*  関数名　　: Sub asMsgHTML(apintMsgCd) 
'*  版数　　　: 001
'*  機能概要　: メッセージ表示時のHTML文作成
'*  引数　　　: apintMsgCd :メッセージの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/23 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	Dim apstrMsg  'メッセージ
	
	'メッセージ分別
	select case apintMsgCd
		case 0
			apstrMsg = "検索データはありませんでした"
		case 1
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 2
			apstrMsg = "業者コード「" & aglngGyosyaMsg & "」・企業コード「" & aglngKigyoMsg & "」・<br>"
			apstrMsg = apstrMsg & "客層コード「'" & aglngSyokuzaiMsg & "'」は、他のユーザにより<br>"
			apstrMsg = apstrMsg & "データが削除されています"
		case 3
			apstrMsg = "更新に失敗しました"
		case 4
			apstrMsg = "更新が終了しました"
		case 99
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	'HTML作成
%>
	<body onload="CommandRedrawNone();">
	<form action="command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>" name="frmCommit" target="fraCommand">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</form>
	<script language=javascript>
	<!--
	parent.fraCommand.location.href='command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>';
	--></script>
	</body>
	</html>
	
<%
end sub
%>
