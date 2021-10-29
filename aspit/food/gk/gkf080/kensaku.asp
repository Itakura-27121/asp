<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    :2001/02/21 Ver 001 版数を001とする  by山本
'*              : 2008/03/19 支払日・支払先名のﾃﾞﾌｫﾙﾄ値を設定・自社仕入先CDでのソート機能追加 by 大庭
'*              : 2012/01/16 支払伝票自動起票機能追加 by 酒匂
'*              : 2019/04/08 No.18_015 軽減税率対応(s-57) by 川浪
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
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
<link rel="StyleSheet" type="text/css" href="<% = Buying_STYLESHEET %>">
<script language="javascript">
<!--
	history.forward(); 

//新規登録時の曜日設定
function afGetYoubiShinki()
{
	<% csGetDayname "document.frmSearch.selshinkiShiharaibi_Year","document.frmSearch.selshinkiShiharaibi_Month","document.frmSearch.selshinkiShiharaibi_Day","tdShiharai" %>
	return true;
}
//*************************ｳｲﾝﾄﾞｳの制御(start)**************************
var subWin;
function asCloseWin()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//*************************ｳｲﾝﾄﾞｳの制御(end)**************************

//曜日名取得
function afGetYoubi(xDay1,xDay2,xDay3)
{
	var chkDate = new Date(xDay1,xDay2 - 1,xDay3);
	if (chkDate.getDay()==0){
		tdShiharai.innerText = " (日)";
		}
	if (chkDate.getDay()==1){
		tdShiharai.innerText = " (月)";
		}
	if (chkDate.getDay()==2){
		tdShiharai.innerText = " (火)";
		}
	if (chkDate.getDay()==3){
		tdShiharai.innerText = " (水)";
		}
	if (chkDate.getDay()==4){
		tdShiharai.innerText = " (木)";
		}
	if (chkDate.getDay()==5){
		tdShiharai.innerText = " (金)";
		}
	if (chkDate.getDay()==6){
		tdShiharai.innerText = " (土)";
		}
}


//仕入先選択ｻﾌﾞｳｨﾝﾄﾞｳOPEN
function asOpenSiireSubWin(vstrShiire,vSortFlg){
	var url
	var option
	
	url = '../gkf070/subwin_shiire/shiire_search.asp?selShiire=' + vstrShiire + '&hidSort=' + vSortFlg;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
-->
</script>
</head>

<%
	Dim agstrShiharaiMethod     '支払方法
	Dim xSQL                    'SQL文
	Dim aglngKigyoCd			'企業コード
	dim xArray()				'新規登録時の配列
	dim agstrKekkaFlg			'結果フラグ
	dim aglngDataTotal			'ﾃﾞｰﾀ数
	dim xIdx					'配列添え字
	dim aglngLastDenNo			'最新伝票ナンバー
	dim agstrTblData()			'配列名
	dim xResultFlg
	
	Dim agstrShiharaibi			'支払日
	Dim agstrShiharaisaki		'支払先CD
	Dim agstrShiharaisakiNm		'支払先名称
	Dim agstrErrStr				'エラーメッセージ用
	
	call csOpenSiireSubWin
	call asMain

Sub asMain()	
	'企業コードセット
	aglngKigyoCd = Session("wk_ComCD")

	'更新時
	if request("hidPhase") = 0 then
			
			xSQL = " SELECT K_支払伝票HF.支払日, K_支払伝票HF.仕入先CD," & _
				   " M_企業仕入先.仕入先略称, M_企業仕入先.支払方法," & _
				   " K_支払伝票HF.更新日付" & _ 
                   " FROM (K_支払伝票HF INNER JOIN M_企業仕入先" & _
                   " ON K_支払伝票HF.企業CD = M_企業仕入先.企業CD AND K_支払伝票HF.仕入先CD = M_企業仕入先.仕入先CD)" & _
                   " Where K_支払伝票HF.企業CD =" & aglngKigyoCd & _
                   " AND K_支払伝票HF.伝票番号 =" & request("hidDenpyouNo")

			'検索データの取得
			xResultFlg = cfMkArraySearchData(xSQL,aglngDataTotal,agstrTblData,true)
    
			select case xResultFlg
				'データなし
				case SQL_DATA_NONE
					agstrErrStr = "データがありませんでした(仕入先・支払伝票H)"
					call asDatanone_HTML	
					exit sub
				'NG
				case SQL_NG
					agstrErrStr = "データベースエラー(管理者に問い合わせてください)"
				    call csOutputLogTxt(err.number, "asMain(kensaku.asp):" & err.Description & "【SQL】" & xSQL, "Error","gkf080")
					call asErr_HTML
					exit sub
				'成功
				case else
					agstrShiharaiMethod = agstrTblData(3,0)
					'支払方法
					select case cint(agstrShiharaiMethod)
						case 0	
							agstrShiharaiMethod = "振込"
						case 1
							agstrShiharaiMethod = "現金"
						case 2
							agstrShiharaiMethod = "小切手"
						case 3
							agstrShiharaiMethod = "手形"
						case 4
							agstrShiharaiMethod = "相殺"
					end select
					'支払日
					agstrShiharaibi = agstrTblData(0,0)
					'支払先
					agstrShiharaisaki = agstrTblData(1,0)
					'支払先名
					agstrShiharaisakiNm = agstrTblData(2,0)
					
					'ﾍｯﾀﾞｰ部HTML作成
					call asHeaderHtml
			end select
	'新規登録時
	else
		'2001/06/01 修正 otani
		aglngLastDenNo = "*"
		call asHeaderHtml
	end if
	
end sub
%>

<%
Sub asHeaderHtml()
'************************************************************************
'*  関数名　　: Sub asHeaderHtml() 
'*  版数　　　: 001
'*  機能概要　: ﾍｯﾀﾞｰ部HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:2001/02/21 Ver 001 版数を001とする  by 山本
'*            :2012/01/16 支払伝票自動起票機能追加（支払日を更新可能に） by 酒匂
'************************************************************************
Dim xSQL
Dim xTemp
Dim xDateUpdateFlg           '0:日付更新不可　1：日付更新可

	'日付の更新可否判定
	if request("hidPhase") = "1" then
	'新規登録時
		xDateUpdateFlg = 1
	else
	'更新時
		'買掛締済かどうかチェック
		xSQL = "SELECT 買掛締年月日 FROM S_買掛締F" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " AND 仕入先CD=" & agstrShiharaisaki & _
			   " AND 買掛締年月日>='" & agstrShiharaibi & "'"  
			   
		if cfGetSearchData(xSQL,xTemp,true) = SQL_SUCCESS then 
			xDateUpdateFlg = 0 '買掛締済→日付更新不可
		Else
			'買掛仮締済かどうかチェック
			xSQL = "SELECT 買掛締年月日 FROM S_買掛仮締F" & _
				   " WHERE 企業CD=" & aglngKigyoCd & _
				   " AND 仕入先CD=" & agstrShiharaisaki & _
				   " AND 買掛締年月日>='" & agstrShiharaibi & "'"  
				   
			if cfGetSearchData(xSQL,xTemp,true) = SQL_SUCCESS then 
				xDateUpdateFlg = 0 '買掛仮締済→日付更新不可
			Else
				xDateUpdateFlg = 1 '買掛仮締未
			End if
		End if
	end if
%>
<%
'新規登録時
  if request("hidPhase") = "1" then
	  if request("hidNextFlg") <> "1" then %>
	
	<body onload="afGetYoubi(<%=DatePart("yyyy",now)%>,<%=DatePart("m",now)%>,<%=DatePart("d",now)%>);
		asSetShiharaiText();document.frmSearch.selshinkiShiharaibi_Year.focus();frmSearch.submit();" 
		onunload="asCloseWin();">
<%    else 
    '次支払先へボタンから遷移時  %>
	<body onload="afGetYoubi(<%=DatePart("yyyy",now)%>,<%=DatePart("m",now)%>,<%=DatePart("d",now)%>);
		frmSearch.selShiharaisaki.selectedIndex = frmSearch.selShiharaisaki.selectedIndex + 1;
		asSetShiharaiText();document.frmSearch.selshinkiShiharaibi_Year.focus();frmSearch.submit();" 
		onunload="asCloseWin();">		
<%	  end if

'更新時
  else  %>
	<body onload="afGetYoubi('<%=left(agstrShiharaibi,4)%>','<%=mid(agstrShiharaibi,6,2)%>','<%=right(agstrShiharaibi,2)%>');
		frmSearch.submit();">
<%end if%>

    <Table width="100%" height="100%" BORDER=0 CELLSPACING=0 CELLPADDING=0>
	<TR align="center"><td>
	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height=15px>
	<TR>
	<form action="meisai.asp" method="POST" name="frmSearch" target="fraMeisai">
	
	<input type="hidden" name="hidPhase" value="<%=request("hidPhase")%>">
	<%
	if request("hidPhase") = "1" then
	%>
		<input type="hidden" name="hidDenpyouNo" value="<%=aglngLastDenNo%>">
	<%
	else
	%>
		<input type="hidden" name="hidDenpyouNo" value="<%=request("hidDenpyouNo")%>">
		<input type="hidden" name="hidLastKoushinbi" value=<%="'" & agstrTblData(4,0) & "'"%>>
	<%
	end if
	%>
	
	<TD NOWRAP>
    <TABLE BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = Buying_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = Buying_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = Buying_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = Buying_TABLE_TITLE %> height="25px">
			<TD NOWRAP ALIGN="left" WIDTH=90px ><FONT color="white">伝票番号</FONT></TD>
			<%
			'新規登録時伝票番号
			if request("hidPhase")="1" then
			%>
			<TD NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH=260px><%=aglngLastDenNo%></TD>
			<%
			'更新時
			else
			%>
			<TD NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH=260px><%=request("hidDenpyouNo")%></TD>
			<%
			end if
			%>
		</TR>
		<TR bgcolor=<% = Buying_TABLE_TITLE %>  height="25px">
			<TD NOWRAP ALIGN="left" ><FONT color=white>支払日</FONT></TD>
			<%
			'支払日(更新可)
			if xDateUpdateFlg = 1 then
			%>
			<TD NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>">
			<%
				call asSetShiharaibi
			%>
				<input type="hidden" name="hidShiharaibi" value="<%=agstrShiharaibi%>">
			</td>
			<%
			'支払日(更新不可)
			else
			%>
			<TD NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>"><%=agstrShiharaibi%><font id="tdShiharai"></font></TD>
			<input type="hidden" name="hidShiharaibi" value="<%=agstrShiharaibi%>">
			<%
			end if
			%>			
		</TR>
		<TR bgcolor=<% = Buying_TABLE_TITLE %> height="25px">
			<TD NOWRAP ALIGN="left" ><FONT color="white">支払先名</FONT></TD>
			<%
			'新規登録時支払先
			if request("hidPhase")="1" then
			%>
				<TD NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH=250px>
			<%
				call asSetShiharaisaki
			%>

			<input type="button" name="btnSerchShiharaisaki" value="支払先検索"style="width:75px" 
			     onclick="asOpenSiireSubWin('frmSearch.selShiharaisaki','<%=request("hidSort")%>');">
			</td>
			<%
			'更新時支払先
			else
			%>
			<TD NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>"><%=agstrShiharaisakiNm%>
			<input type="hidden" name="hidShiharaiCd" value="<%=agstrShiharaisaki%>">
			<input type="hidden" name="hidLastShiharaiCd" value="<%=request("hidLastShiharaiCd")%>">
			</td>
			<%
			end if
			%>
		</TR>
		<TR bgcolor=<% = Buying_TABLE_TITLE %> height="25px">
			<TD NOWRAP ALIGN="left"><FONT color="white">支払方法</FONT></TD>
			<%
			'新規登録時支払方法
			if request("hidPhase")="1" then
			%>
			<TD NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>">
			<font id="tdShiharaiMethod" ></TD>		
			<input type="hidden" name="hidShiharaiHouhou">
			<%
			'更新時支払方法
			else
			%>
			<TD NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>"><%=agstrShiharaiMethod%></TD>		
			<input type="hidden" name="hidShiharaiHouhou" value="<%=cint(agstrTblData(3,0))%>">
			<%
			end if
			%>
	    
	    </TR>
		<TR bgcolor=<% = Buying_TABLE_TITLE %> height="25px">
			<TD NOWRAP ALIGN="left"><FONT color=white>合計支払金額</FONT></TD>
	        <TD NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" >
			<font id="tdGokeiKin" >0</font></TD>
	    </TR>
	    <input type="hidden" name="hidSort" value="<%=request("hidSort")%>">
	</table>
    </form>

</body>
</html>
<%
end sub
%>

<%
Sub asSetShiharaibi()
'************************************************************************
'*  関数名　　: Sub asSetShiharaibi() 
'*  版数　　　: 001
'*  機能概要　: ﾍｯﾀﾞｰ部の支払日データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
	dim apstrYear_First		'年始め
	dim apstrYear_Last		'年終わり
    dim apstrYear_Now       '現在の年
    dim apstrMonth_Now      '現在の月
    dim apstrDay_Now        '現在の日
	dim apIdx
	dim xDefaultDate
	
	
	
	'年月日セット
	'　　－－新規登録時
	if request("hidPhase")="1" then
		apstrYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
		apstrYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
		
		xDefaultDate=request("hidShiharaibi")
	Else
	'　　－－更新時	
		apstrYear_First = DatePart("yyyy",dateadd("yyyy",-1,agstrShiharaibi))
		apstrYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))	
		
		xDefaultDate=agstrShiharaibi
	End If		
			
	
	if xDefaultDate = "" then
		apstrYear_Now = DatePart("yyyy",now)
		apstrMonth_Now = DatePart("m",now)
		apstrDay_Now = DatePart("d",now)
	else
		apstrYear_Now = DatePart("yyyy",xDefaultDate)
		apstrMonth_Now = DatePart("m",xDefaultDate)
		apstrDay_Now = DatePart("d",xDefaultDate)	
	end if	


%>	
		<select size="1" id="shinkiShiharaibi_Y" name="selshinkiShiharaibi_Year" style="HEIGHT: 22px; WIDTH: 55px"
		onchange="afGetYoubiShinki();" >
		<%
		for apIdx = apstrYear_First to  apstrYear_Last
			if cstr(apIdx) = cstr(apstrYear_Now) then
		%>
			    <option selected value="<%=apIdx%>"><%=apIdx%></option>
		<%
		    else
		%>        
		        <option value="<%=apIdx%>"><%=apIdx%></option>
		<%
		    end if
		next 
		%>
		</select>
		<label>年</label>
<%
	'月セット
%>
		<select size="1" id="Shiharaibi_M" name="selshinkiShiharaibi_Month" style="HEIGHT: 22px; WIDTH: 40px"
		onchange="afGetYoubiShinki();">
		<%
		for apIdx = 1 to  12
			if cstr(apIdx) = cstr(apstrMonth_Now) then
		%>
			    <option selected value="<%=apIdx%>"><%=apIdx%></option>
		<%
		    else
		%>        
		        <option value="<%=apIdx%>"><%=apIdx%></option>
		<%
		    end if
		next 
		%>
		</select>
		<label>月</label>
<%
	'日セット
%>
		<select size="1" id="Hattyubi_Day" name="selshinkiShiharaibi_Day" style="HEIGHT: 22px; WIDTH: 40px"
		onchange="afGetYoubiShinki();">
		<%
		for apIdx = 1 to  31
			if cstr(apIdx) = cstr(apstrDay_Now) then
		%>
			    <option selected value="<%=apIdx%>"><%=apIdx%></option>
		<%
		    else
		%>        
		        <option value="<%=apIdx%>"><%=apIdx%></option>
		<%
		    end if
		next 
		%>
		</select>
		<label>日</label>
		<FONT id="tdShiharai"></FONT>
<%
end sub
%>

<%
Sub asSetShiharaisaki()
'************************************************************************
'*  関数名　　: Sub asSetShiharaisaki() 
'*  版数　　　: 001
'*  機能概要　: ﾍｯﾀﾞｰ部の仕入先データセット(新規登録時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:2001/02/21 Ver 001 版数を001とする  by 山本
'*            :2019/04/08 No.18_015 軽減税率対応(s-57) by 川浪
'************************************************************************
	
Dim xSelIdx
	
	'仕入先情報取得
	xSQL = " SELECT 仕入先CD, 仕入先略称, 支払方法" & _
           " FROM M_企業仕入先" & _
           " WHERE 企業CD = " & aglngKigyoCd & _ 
           " AND 残高管理区分=1"

     
    'if request("hidSort") = "0" then
		'仕入先CD優先
	'	xSQL = xSQL & " ORDER BY 仕入先CD"
    'else
		'自社仕入先CD優先
		xSQL = xSQL & " order by "
		xSQL = xSQL & " case when 自社仕入先CD is null or 自社仕入先CD = '' "
		xSQL = xSQL & "   then right('0000000' + convert(varchar,仕入先CD),8) "
		xSQL = xSQL & "   else case when isnumeric(自社仕入先CD)=0"
		xSQL = xSQL & "          then 自社仕入先CD "
		xSQL = xSQL & "          else right('0000000' + convert(varchar, 自社仕入先CD),8) end"
		xSQL = xSQL & " end"
    'end if      
           

	agstrKekkaFlg = cfMkArraySearchData(xSQL,aglngDataTotal,xArray,true)
	
	select case agstrKekkaFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		aglngDataTotal = 0
		agstrErrStr = "データがありませんでした(M_企業仕入先)"
		call asDatanone_HTML	
		exit sub
	case SQL_NG
	'エラー
		call asErr_HTML
	    call csOutputLogTxt(err.number, "asSetShiharaisaki(kensaku.asp):" & err.Description & "【SQL】" & xSQL, "Error","gkf080")
    	exit sub
	case else
		'支払方法セット
		call asSetShinaraiMethod(xArray,aglngDataTotal)
		
		%>	
		<SELECT size=1 name="selShiharaisaki" onChange="asSetShiharaiText();" onfocus="asSetShiharaiText();"style="HEIGHT: 22px; WIDTH: 163px">
			<%
			for xIdx=0 to ubound(xArray,2)
			
				if (request("hidNextFlg") <> "1" and xIdx = 0) or _
				   (request("hidNextFlg") = "1" and cstr(xArray(0,xIdx)) = trim(request("hidShiharaiCd"))) then
			%>
				<option selected value="<%=xArray(0,xIdx)%>"><%=xArray(1,xIdx)%></option>
			<%
				else
			%>
				<option value="<%=xArray(0,xIdx)%>"><%=xArray(1,xIdx)%></option>
			<%
				end if
			next
			%>
		</select>
		<input type="hidden" name="hidLastShiharaiCd" value="<%=xArray(0,aglngDataTotal-1)%>">
<%
	end select
end sub
%>

<% 
Sub asSetShinaraiMethod(ByVal apAryShiharaiMethod, ByVal apRecCnt)
'**************************************************************************************
'*	関数名	  :asSetShinaraiMethod(ByVal apAryShiharaiMethod, ByVal apRecCnt)
'*  版数　　　: 001
'*  機能概要　: 対象仕入先に対する支払方法のセット
'*  引数　　　: apAryShiharaiMethod   支払方法が格納されている配列
'*            : apRecCnt　レコード数
'*  戻り値　　: 無し
'*  備考　　　:	
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'**************************************************************************************

%>	
		<SCRIPT LANGUAGE="JavaScript">
		<!--
		
		//一次元配列宣言
		//支払方法
		apArrayMethod = new Array	
	
		//二次元配列の定義(支払方法)
		for (idx=0;idx < 2;idx++) {
			apArrayMethod[idx] = new Array
		}
		
		<%
		Dim idx
		'配列に値をセット(支払方法)
		for idx =0 to clng(apRecCnt) - 1
		%>
			apArrayMethod[0][<%=idx%>] = "<%=apAryShiharaiMethod(0,idx)%>"   //仕入先
			apArrayMethod[1][<%=idx%>] = "<%=apAryShiharaiMethod(2,idx)%>"   //支払方法
		<%
		next
		%>
		
		//********************************************************************************
		//*	関数名	:	asSetShiharaiText()
		//* 処理概要:   仕入先コンボに対する支払方法のセット
		//*	引数	:	無し
		//********************************************************************************
		function asSetShiharaiText() {
		
		    //選択支払先と配列のﾃﾞｰﾀが一致したらブレイク
			for (var xIdx = 0; xIdx < <%=apRecCnt%>; xIdx++){
				if (document.frmSearch.selShiharaisaki.value == apArrayMethod[0][xIdx]){
				break;	
				}
			}
			//支払方法(明細追加時のデフォルト値を取得する)
			document.frmSearch.hidShiharaiHouhou.value = apArrayMethod[1][xIdx]
			
			//支払方法セット
			if (apArrayMethod[1][xIdx] == 0){
				tdShiharaiMethod.innerText = "振込"	
			}

			if (apArrayMethod[1][xIdx] == 1){
				tdShiharaiMethod.innerText = "現金"	
			}

			if (apArrayMethod[1][xIdx] == 2){
				tdShiharaiMethod.innerText = "小切手"	
			}

			if (apArrayMethod[1][xIdx] == 3){
				tdShiharaiMethod.innerText = "手形"	
			}

			if (apArrayMethod[1][xIdx] == 4){
				tdShiharaiMethod.innerText = "相殺"	
			}
			return true;
		}

		-->
		</SCRIPT>
<%
end sub
%>

<%
Sub asDatanone_HTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: データなしHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoDataNone()
	{
		top.location.href = "Data_none.asp?errMsg=<% = agstrErrStr %>" 
	}
	-->
	</script>
	<body OnLoad="GotoDataNone();"></body>

<%
End Sub
%>

<%
Sub asErr_HTML()
'************************************************************************
'*  関数名　　: Sub asErr_HTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "Data_none.asp?errMsg=<% = agstrErrStr %>"
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>

<%
End Sub
%>

