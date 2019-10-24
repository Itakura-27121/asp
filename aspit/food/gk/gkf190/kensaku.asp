<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 買掛明細照会画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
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
-->
</script>
</head>

<%
	Dim agstrShiharaiMethod     '支払方法
	Dim xSQL                    'SQL文
	Dim aglngKigyoCd			'企業CD
	Dim aglngFCKigyoCd			'FC親企業CD
	Dim agstrFCKigyoNm			'FC親企業名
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
	
	Dim agstrSiiesakiMData()	'仕入先Mデータ
	Dim aglngSiiesakiCnt		'仕入先Mデータ件数
	Dim agShiiresakiResult		'検索結果
	Dim agstrKigyoMData()		'企業Mデータ
	Dim aglngKigyoCnt			'企業Mデータ件数
	Dim agKigyoResult			'検索結果

	call csOpenSiireSubWin
	call asMain

Sub asMain()	
	'企業コードセット
	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngFCKigyoCd = request("selKigyo")	'FC親企業CD

	'マスタ情報の取得(FC登録先＆仕入先)
	if Not afSelKigyoM() then exit sub

	'支払方法セット
	call asSetShiharaiMethod(agstrSiiesakiMData,aglngSiiesakiCnt)

	call csChgSecondListValue

	cgstrSecondValueNm	= "valShiiresaki"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtShiiresaki"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntShiiresaki"								'仕入先リスト企業毎カウント JAVA格納配列名
	call csMoveArray(agstrKigyoMData,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrSiiesakiMData,cgintSecond)					'配列セット(仕入先)
	call csMakeSecondArray(agShiiresakiResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	'更新時
	if request("hidPhase") = 0 then
		xSQL = " SELECT K_FC支払伝票HF.支払日, K_FC支払伝票HF.仕入先CD,"
		xSQL=xSQL & " M_企業仕入先.仕入先略称, M_企業仕入先.支払方法,"
		xSQL=xSQL & " K_FC支払伝票HF.更新日付,M_企業.企業略称"
        xSQL=xSQL & " FROM K_FC支払伝票HF INNER JOIN M_企業仕入先"
        xSQL=xSQL & " ON K_FC支払伝票HF.FC親企業CD = M_企業仕入先.企業CD"
        xSQL=xSQL & " AND K_FC支払伝票HF.仕入先CD = M_企業仕入先.仕入先CD"
        xSQL=xSQL & " LEFT JOIN M_企業 ON K_FC支払伝票HF.FC親企業CD = M_企業.企業CD"
        xSQL=xSQL & " Where K_FC支払伝票HF.企業CD =" & aglngKigyoCd
		if aglngFCKigyoCd <> "" then
			xSQL=xSQL & " AND K_FC支払伝票HF.FC親企業CD = " & aglngFCKigyoCd
		end if
        xSQL=xSQL & " AND K_FC支払伝票HF.伝票番号 =" & request("hidDenpyouNo")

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
			'FC親企業名
			agstrFCKigyoNm = agstrTblData(5,0)
			'ﾍｯﾀﾞｰ部HTML作成
			call asHeaderHtml
		end select
	'新規登録時
	else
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
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
	<%
	'新規登録時
	if request("hidPhase") = "1" then
	%>
	<body onload="afGetYoubi(<%=DatePart("yyyy",now)%>,<%=DatePart("m",now)%>,<%=DatePart("d",now)%>);
		document.frmSearch.selshinkiShiharaibi_Year.focus();frmSearch.submit();
		csChgSecondListValue(frmSearch.selShiharaisaki,frmSearch.selKigyo.selectedIndex,null,false,false,valShiiresaki,txtShiiresaki,cntShiiresaki);
		asSetShiharaiText();" onunload="asCloseWin();">
	<%
	'更新時
	else
	%>
	<body onload="afGetYoubi('<%=left(agstrShiharaibi,4)%>','<%=mid(agstrShiharaibi,6,2)%>','<%=right(agstrShiharaibi,2)%>');
	frmSearch.submit();">
	<%
	end if
	%>
    <table width="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="center"><td>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="15px">
	<tr>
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
		<input type="hidden" name="hidLastKoushinbi" value="<%="'" & agstrTblData(4,0) & "'"%>">
	<%
	end if
	%>
	
	<td NOWRAP>
    <table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = Buying_TABLE_BORDERCOLOR %>" bordercolordark="<% = Buying_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = Buying_TABLE_BORDERCOLORLIGHT %>">
		<!--伝票番号-->
		<tr bgcolor="<% = Buying_TABLE_TITLE %>">
		<td NOWRAP ALIGN="left" WIDTH="100px">
			<font color="white">伝票番号</font></td>
			<%
			'新規登録時伝票番号
			if request("hidPhase")="1" then
			%>
			<td NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH="250px"><%=aglngLastDenNo%></td>
			<%
			'更新時
			else
			%>
			<td NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH="250px"><%=request("hidDenpyouNo")%></td>
			<%
			end if
			%>
		</tr>

		<!--支払日-->
		<tr bgcolor="<% = Buying_TABLE_TITLE %>">
		<td NOWRAP ALIGN="left" WIDTH="100px">
			<font color="white">支払日</font></td>
			<%
			'新規登録時支払日
			if request("hidPhase")="1" then
			%>
			<td NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH="250px">
			<%
				call asSetShiharaibi
			%>
			</td>
			<%
			'更新時支払日
			else
			%>
			<td NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH="250px"><%=agstrShiharaibi%><font id="tdShiharai"></font></td>
				<input type="hidden" name="hidShiharaibi" value="<%=agstrShiharaibi%>">
			<%
			end if
			%>
		</tr>

		<!--FC企業名-->
		<tr bgcolor="<% = BUYING_TABLE_TITLE %>">
		<td NOWRAP ALIGN="left" WIDTH="100px" >
			<font color="white">FC企業名</font></td>
			<%
			'新規登録時支払先
			if request("hidPhase")="1" then
			%>
			<td NOWRAP HEIGHT="20px" bgcolor="<% = BUYING_TABLE_FIELD %>" colspan=2>
				<select size="1" id="selKigyoId" name="selKigyo" style="WIDTH:100%" 
				 onchange="csChgSecondListValue(frmSearch.selShiharaisaki,frmSearch.selKigyo.selectedIndex,null,false,false,valShiiresaki,txtShiiresaki,cntShiiresaki);selShiharaisaki.selectedIndex=0;asSetShiharaiText();">
				<%
				call csMakeList(agstrKigyoMData,0,1,null,false,aglngKigyoCnt)
				%>
				</select></td>
			<%
			'更新時支払先
			else
			%>
			<td NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH="250px"><%=agstrFCKigyoNm%>
				<input type="hidden" name="hidFCKigyoCd" value="<%=aglngFCKigyoCd%>">
			</td>
			<%
			end if
			%>
		</tr>

		<!--支払先名-->
		<tr bgcolor="<% = Buying_TABLE_TITLE %>">
		<td NOWRAP ALIGN="left" WIDTH="100px">
			<font color="white">支払先名</font></td>
			<%
			'新規登録時支払先
			if request("hidPhase")="1" then
			%>
				<td NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH="250px">
			<%
				'call asSetShiharaisaki
			%>
				<select id="selShiharaisakiId" name="selShiharaisaki" onChange="asSetShiharaiText();" style="WIDTH:100%">
				<!--
				<option selected value="0">選択なし</option>
				-->
				</select></td>
			</td>
			<%
			'更新時支払先
			else
			%>
			<td NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH="250px"><%=agstrShiharaisakiNm%>
			<input type="hidden" name="hidShiharaiCd" value="<%=agstrShiharaisaki%>">
			</td>
			<%
			end if
			%>
		</tr>

		<!--支払方法-->
		<tr bgcolor="<% = Buying_TABLE_TITLE %>">
		<td NOWRAP ALIGN="left" WIDTH="100px">
			<font color="white">支払方法</font></td>
			<%
			'新規登録時支払方法
			if request("hidPhase")="1" then
			%>
			<td NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH="250px">
			<font id="tdShiharaiMethod"></td>
			<input type="hidden" name="hidShiharaiHouhou">
			<%
			'更新時支払方法
			else
			%>
			<td NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH="250px"><%=agstrShiharaiMethod%></td>		
			<input type="hidden" name="hidShiharaiHouhou" value="<%=cint(agstrTblData(3,0))%>">
			<%
			end if
			%>
	    </tr>

		<!--合計支払金額-->
		<tr bgcolor="<% = Buying_TABLE_TITLE %>">
		<td NOWRAP ALIGN="left" WIDTH="100px">
			<font color="white">合計支払金額</font></td>
	        <td NOWRAP ALIGN="left" bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH="250px">
			<font id="tdGokeiKin">0</font></td>
	    </tr>
	</table>
    </form>

</body>
</html>
<%
end sub
%>

<%
function afSelKigyoM()
'************************************************************************
'*  関数名　　: afSelKigyoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入先名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xSql		'SQL文字列
Dim xResult		'検索結果

	afSelKigyoM = False

	'FC登録先企業の取得
	xSql = " SELECT M_店舗.企業CD,M_企業.企業略称,M_企業.締日 FROM M_店舗,M_企業" & _
	       "  WHERE M_店舗.企業CD = M_企業.企業CD" & _
	       "    AND M_店舗.FCｵｰﾅｰ企業CD = " & aglngKigyoCd & _
	       " GROUP BY M_店舗.企業CD,M_企業.企業略称,M_企業.締日" & _
	       " ORDER BY M_店舗.企業CD" 

	'検索データの取得
	agKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,agstrKigyoMData,True)
	select case agKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
        agstrErrStr = "マスタに必要なデータがありません(企業・店舗マスタ)"
		call asDatanone_HTML
		exit function
	case SQL_NG
	'Dbエラー時処理
        agstrErrStr = "データベースエラー(管理者に問い合わせてください)"
		call asErr_HTML
		exit function
	end select

	'仕入先情報の取得	
	xSql = " SELECT M_企業.企業CD,M_仕入先.仕入先CD,M_仕入先.仕入先略称," & _
		   "        CASE WHEN MAX買掛.締年月日 IS NULL " & _
		   "        THEN convert(varchar,M_企業仕入先.締日) ELSE MAX買掛.締年月日 END," & _
		   "        M_企業仕入先.支払方法" & _
		   " FROM M_店舗 LEFT JOIN M_企業" & _
		   "    ON M_店舗.企業CD = M_企業.企業CD" & _
		   " LEFT JOIN M_店舗仕入先選択" & _
		   "    ON M_店舗.企業CD = M_店舗仕入先選択.企業CD AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD" & _
		   " LEFT JOIN M_企業仕入先" & _
		   "    ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD" & _
		   "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD" & _
		   " LEFT JOIN M_仕入先" & _
		   "    ON M_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD" & _
		   " LEFT JOIN (SELECT 企業CD,仕入先CD,MAX(買掛締年月日) AS 締年月日 FROM S_FC買掛締F GROUP BY 企業CD,仕入先CD) MAX買掛 " & _
		   "    ON M_店舗仕入先選択.企業CD = MAX買掛.企業CD AND M_店舗仕入先選択.仕入先CD = MAX買掛.仕入先CD" & _
		   " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & aglngKigyoCd & _
		   " GROUP BY M_企業.企業CD,M_仕入先.仕入先CD,M_仕入先.仕入先略称,MAX買掛.締年月日,M_企業仕入先.締日," & _
		   "          M_企業仕入先.支払方法" & _
		   " ORDER BY M_企業.企業CD,M_仕入先.仕入先CD"

	'検索データの取得
	agShiiresakiResult = cfMkArraySearchData(xSql,aglngSiiesakiCnt,agstrSiiesakiMData,True)

	select case agShiiresakiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
        agstrErrStr = "マスタに必要なデータがありません(企業・企業仕入先マスタ)"
		call asDatanone_HTML
		exit function
	case SQL_NG
	'Dbエラー時処理
        agstrErrStr = "データベースエラー(管理者に問い合わせてください)"
		call asErr_HTML
		exit function
	end select
	
	afSelKigyoM = True 
	
end function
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
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
	dim apstrYear_First		'年始め
	dim apstrYear_Last		'年終わり
    dim apstrYear_Now       '現在の年
    dim apstrMonth_Now      '現在の月
    dim apstrDay_Now        '現在の日
	dim apIdx
	
	'年月日セット
	apstrYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	apstrYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
    apstrYear_Now = DatePart("yyyy",now)
    apstrMonth_Now = DatePart("m",now)
    apstrDay_Now = DatePart("d",now)

%>	
		<select size="1" id="shinkiShiharaibi_Y" name="selshinkiShiharaibi_Year" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubiShinki();">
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
		<select size="1" id="Shiharaibi_M" name="selshinkiShiharaibi_Month" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubiShinki();">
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
		<select size="1" id="Hattyubi_Day" name="selshinkiShiharaibi_Day" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubiShinki();">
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
		<font id="tdShiharai"></font>
<%
end sub
%>

<%
'●未使用●
Sub asSetShiharaisaki()
'************************************************************************
'*  関数名　　: Sub asSetShiharaisaki() 
'*  版数　　　: 001
'*  機能概要　: ﾍｯﾀﾞｰ部の仕入先データセット(新規登録時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
	
	'仕入先情報取得
	xSQL = " SELECT 仕入先CD, 仕入先略称, 支払方法" & _
           " FROM M_企業仕入先" & _
           " WHERE 企業CD = " & aglngKigyoCd & _
           " ORDER BY 仕入先CD"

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
		exit sub
	case else
		'支払方法セット
		call asSetShinaraiMethod(xArray,aglngDataTotal)
		
		%>	
		<select size="1" name="selShiharaisaki" onChange="asSetShiharaiText();" style="HEIGHT: 22px; WIDTH: 160px">
			<%
			for xIdx=0 to ubound(xArray,2)
				if xIdx = 0 then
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
<%
	end select
end sub
%>

<% 
Sub asSetShiharaiMethod(ByVal apAryShiharaiMethod, ByVal apRecCnt)
'**************************************************************************************
'*	関数名	  :asSetShiharaiMethod(ByVal apAryShiharaiMethod, ByVal apRecCnt)
'*  版数　　　: 001
'*  機能概要　: 対象仕入先に対する支払方法のセット
'*  引数　　　: apAryShiharaiMethod   支払方法が格納されている配列
'*            : apRecCnt　レコード数
'*  戻り値　　: 無し
'*  備考　　　:	
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'**************************************************************************************

%>	
		<script LANGUAGE="JavaScript">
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
			apArrayMethod[0][<%=idx%>] = "<%=apAryShiharaiMethod(1,idx)%>"   //仕入先
			apArrayMethod[1][<%=idx%>] = "<%=apAryShiharaiMethod(4,idx)%>"   //支払方法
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
		</script>
<%
end sub
%>

<%
Sub asDatanone_HTML()
'************************************************************************
'*  関数名　　: Sub asDatanone_HTML() 
'*  版数　　　: 001
'*  機能概要　: データなしHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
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
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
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

