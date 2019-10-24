<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 入金入力の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/09 Ver 001 版数を001とする  by t.tanaka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=GO_STYLESHEET%>">

<script Language="JavaScript">
<!--
history.forward(); //ブラウザの戻るボタンを無効化

//デフォルト表示件数の取得
function asSetKensu(){
	var jKensu = csGetCookie("DefaultKensu");
	if (jKensu==""){jKensu=15;}
	frmSearch.selHyoujiKensuList.value=jKensu;
}

//表示件数セット
function asSetCookie(){
	csSetCookie("DefaultKensu",frmSearch.selHyoujiKensuList.value);
}

//ｴﾗｰﾁｪｯｸ
function afErrChk(){
	//企業名・選択ﾁｪｯｸ
	if (document.frmSearch.selKigyo.value == "")
		{alert("企業名を選択してください");
		document.frmSearch.selKigyo.focus();
		return false;}
		
	//入金日付・必須ﾁｪｯｸ
	if ((document.frmSearch.hidStrYear.value==''&&document.frmSearch.hidStrMonth.value==99&&document.frmSearch.hidStrDay.value==99)==true){
		alert("入金日付を設定して下さい")
		document.frmSearch.hidStrYear.focus();
		return false;
	}
	//入金日付・全角⇒半角
	<% csToHankaku "document.frmSearch.hidStrYear" %>
	//入金日付・数値チェック
	<% csIsCode "document.frmSearch.hidStrYear" %>
	//入金日付・日付妥当性ﾁｪｯｸ
	<%csChkDate "document.frmSearch.hidStrYear","document.frmSearch.hidStrMonth","document.frmSearch.hidStrDay"%>
	//入金日付・範囲ﾁｪｯｸ
	if (afNengetuChk(document.frmSearch.hidStrYear.value)==false){
		document.frmSearch.hidStrYear.focus();
		return false;
	}
	return true;
}

//入金日付・範囲ﾁｪｯｸ(ｼｽﾃﾑ年-2～ｼｽﾃﾑ年+1はＯＫ)
function afNengetuChk(xYear)
{
	dd = new Date();
	if ((frmSearch.hidStrYear.value<(dd.getFullYear()-2)) || (frmSearch.hidStrYear.value>(dd.getFullYear()+1))){
			alert("入金日付は「" + (dd.getFullYear()-2) + "～" + (dd.getFullYear()+1) + "」年の範囲で設定して下さい");
			return false;
	}		
	return true;
}

//曜日名表示
function afGetYobi()
{
	<% csGetDayname "document.frmSearch.hidStrYear", _
					"document.frmSearch.hidStrMonth", _
					"document.frmSearch.hidStrDay","idYobi" %>			
	return true;
}

//-->
</script>
</head>
<%
Dim aglngKigyoCd			'企業CD(R)
Dim aglngKigyoCd_JE			'企業CD(E)

Dim aglngTotalData			'検索データ総数
Dim agstrResultFlg			'検索結果フラグ
	
Dim apPhaseFlg

Dim apArrayKigyoData()		'大分類の配列
Dim apArrayKigyoCnt			'大分類のカウント

	'メイン
	Call Main
%>
<%
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	Call csGetCookie'ｸｯｷｰの取得
	Call csSetCookie'ｸｯｷｰのｾｯﾄ

	'企業CD
	aglngKigyoCd = Session("WK_ComCD")
	
	'M_大分類を検索し、データを配列に格納
	if afGetArray_Kigyo() = false then exit sub
	
	call asEditHTML
	
end sub
%>

<%
Sub asEditHTML
Dim apintIdx2
Dim xNow
Dim xToDay
Dim xSysYobi
Dim xYear_Now
Dim xYear_First
Dim xYear_Last
Dim xMonth
Dim xDay
Dim xYobi
Dim xSelectDay
Dim xlngIdx

	xNow		= date
	xToDay		= DatePart("d",xNow)
	xSysYobi	= WeekdayName(Weekday(xNow), True)
	xNow		= DateAdd("D", -1, DateSerial(Year(xNow), Month(xNow) + 1, 1))
	xYear_Now	= DatePart("yyyy",xNow)
	xYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	xYear_Last	= DatePart("yyyy",dateadd("yyyy",1,now))
	xMonth		= DatePart("m",xNow)
	xDay		= DatePart("d",xNow)
	xYobi		= WeekdayName(Weekday(xNow), True)
	
%>

<body onload="asSetKensu();afGetYobi();">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table ALIGN="center" WIDTH="350px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<%=GO_TABLE_BORDERCOLOR%>" bordercolordark="<%=GO_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=GO_TABLE_BORDERCOLORLIGHT%>" style="margin-top: 15px;">
	<!--表示件数-->
	<tr>
		<td NOWRAP WIDTH="15%" bgcolor="<%=GO_TABLE_TITLE%>"><font color="white">表示件数</font></td>
		<td NOWRAP bgcolor="<%=GO_TABLE_FIELD%>">
			<select size="1" id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>件</td></tr>
		
		<TR><TD NOWRAP bgcolor="<% = GO_TABLE_TITLE %>">
			<font color="white">企業名(E)</font></td>
			<TD NOWRAP align="center">
			<!--<td NOWRAP align="center" bgcolor="<% =GO_TABLE_FIELD %>">-->
			    <select Multiple size="4" name="selKigyo" style="WIDTH:100%" ALIGN="center">
				<%
				call csMultiList(apArrayKigyoData, 0, 1,"NOSELECT","選択なし", apArrayKigyoCnt)
				%>
				</select></td></TR>
				
		<TR><td bgcolor="<% = GO_TABLE_TITLE %>"><font color="white">入金日付</font></td>
			<td noWrap width="41%" HEIGHT="20px" bgcolor="<% = GO_TABLE_FIELD %>">	

					<select size="1" name="hidStrYear" style="HEIGHT: 22px; WIDTH: 55px"
					onchange="afGetYobi();">
				<%	for xlngIdx = xYear_First to  xYear_Last
						if cstr(xlngIdx) = cstr(xYear_Now) then %>
						    <option selected value=<%=xlngIdx%>><%=xlngIdx%></option>
					<%  else %>        
					        <option value=<%=xlngIdx%>><%=xlngIdx%></option>
					<%  end if
					next %>
					</select>年		
			
					<select size="1" name="hidStrMonth" style="WIDTH: 40px" onchange="afGetYobi();">
							<%for apintIdx2 = 1 to 12%>
								<%if apintIdx2 = xMonth then%>
									<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
								<%else%>
									<option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
								<%end if%>
							<%next %></select>月

					<select size ="1" name="hidStrDay" style="WIDTH: 40px" onchange="afGetYobi();">
					<%if apArrayKigyoCnt<>0 then%>
						<%if cint(apArrayKigyoData(3,0)) = 99 then
							xSelectDay= xDay
						else
							xSelectDay = cint(apArrayKigyoData(3,0))
						end if%>
					<%else
						xSelectDay = xToDay
						xYobi = xSysYobi
					end if%>
					
					<%for apintIdx2 = 1 to 31%>
						<%if apintIdx2 = cInt(xSelectDay) then%>
							<option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
						<%else%>	
							<option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
						<%end if%>
					<%next%>
					</select>日 <FONT id="idYobi"></FONT></td></TR>
	</table>
		<input type="hidden" name="hidPhaseFlg" value="1">
	</form>
</body>
</html>
<%
end sub
%>

<%
function afGetArray_Kigyo()
'************************************************************************
'*  関数名　　    : function afGetArray_Kigyo() 
'*  版数　　　    : 001
'*  機能概要　    : 対象の企業データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　    : 2006/08/09 Ver 001 版数を001とする  by t.tanaka
'************************************************************************

	afGetArray_Kigyo = false
	
	'SQL文(対象企業抽出)
	xStr = ""
	xStr = xStr & " SELECT M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD, M_企業.企業略称, M_FC管理.企業CD, M_FC管理.入金予定日"
	xStr = xStr & " FROM"
	xStr = xStr & " (SELECT M_店舗.企業CD, M_店舗.FCｵｰﾅｰ企業CD"
	xStr = xStr & " FROM M_店舗 LEFT JOIN M_企業"
	xStr = xStr & " ON M_店舗.FCｵｰﾅｰ企業CD =  M_企業.企業CD"
	xStr = xStr & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	xStr = xStr & " AND FCｵｰﾅｰ企業CD <> 0"
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT FCｻﾞｰ企業CD AS 企業CD, M_店舗.企業CD AS FCｵｰﾅｰ企業CD"
	xStr = xStr & " FROM M_店舗 LEFT JOIN M_企業"
	xStr = xStr & " ON M_店舗.企業CD =  M_企業.企業CD"
	xStr = xStr & " WHERE FCｻﾞｰ企業CD = " & aglngKigyoCd
	xStr = xStr & " ) AS M_FCｼﾞｰ企業CD"
	xStr = xStr & " LEFT JOIN M_企業"
	xStr = xStr & " ON M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD = M_企業.企業CD"
	xStr = xStr & " LEFT JOIN M_FC管理"
	xStr = xStr & " ON M_FCｼﾞｰ企業CD.企業CD = M_FC管理.企業CD"
	xStr = xStr & " AND M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD = M_FC管理.FCｵｰﾅｰ企業CD"
	xStr = xStr & " WHERE M_FC管理.企業CD IS NOT NULL"

	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,apArrayKigyoCnt,apArrayKigyoData,True)
		
	select case agstrResultFlg
		case SQL_NG
		'Dbエラー時処理
		'検索データ総数設定
			agintError=99
			call asErrorHTML()
			exit function
	end select	
	
	afGetArray_Kigyo = true

end function
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/20 Ver 001 版数を001とする  by 林田
'*  更新履歴　: 2006/07/10 Ver 002 全面見直し  by 山村
'************************************************************************
	'HTML作成%>
	
<script language="JavaScript">
<!--
function ajsubmit()
{
	parent.location.href="data_none.asp?pErr=<%=pErr%>" 
}
//-->
</script>
<body onload="ajsubmit();">
</body>
</html>
<%	
end sub
%>

