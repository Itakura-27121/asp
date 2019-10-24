<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 登録画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/05 Ver 001 版数を001とする  by 大谷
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
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "frmNyuryoku.Taisho_YearU","frmNyuryoku.Taisho_MonthU","frmNyuryoku.Taisho_DayU","Yobi" %>
	return true;
}
//登録ボタン押下時データ処理
function afTourokuChk()
{
	
	//伝票番号のブランクチェック
	<% csIsBlank "frmNyuryoku.txtDenpyoNoU","伝票番号" %>

	if (csFuncToHankaku(frmNyuryoku.txtDenpyoNoU)==false){return false;}
	if (csFuncToHankaku(frmNyuryoku.hidKyakusu)==false){return false;}
	if (csFuncToHankaku(frmNyuryoku.hidKingaku)==false){return false;}
	
	if (csFuncIsCode(frmNyuryoku.txtDenpyoNoU,0)==false){return false;}
	if (csFuncIsCode(frmNyuryoku.hidKyakusu,0)==false){return false;}
	if (csFuncIsCode(frmNyuryoku.hidKingaku,0)==false){return false;}
	

	//選択年月日妥当性チェック（システム日付以降はエラー）
	<% csChkDate "frmNyuryoku.Taisho_YearU", "frmNyuryoku.Taisho_MonthU", "frmNyuryoku.Taisho_DayU" %>
	
	if (frmNyuryoku.Taisho_YearU.value + '/' + frmNyuryoku.Taisho_MonthU.value + '/' + frmNyuryoku.Taisho_DayU.value > frmNyuryoku.hidSysDate.value) {
		alert("今日の日付以降は入力できません");
		return false;
	}	

	
	//登録確認
	<% csAskAdd "frmNyuryoku.txtDenpyoNoU" %>
	
	//値を取得
	frmNyuryoku.hidPhase.value=0;
	frmNyuryoku.hidExeFlg.value=0;
	return true;
}


//更新ボタン押下時データ処理
function afKousinChk()
{

	if (csFuncToHankaku(frmNyuryoku.hidKyakusu)==false){return false;}
	if (csFuncToHankaku(frmNyuryoku.hidKingaku)==false){return false;}
	
	if (csFuncIsCode(frmNyuryoku.hidKyakusu,0)==false){return false;}
	if (csFuncIsCode(frmNyuryoku.hidKingaku,0)==false){return false;}


	//更新確認
	<% csAskEdit "frmNyuryoku.hidJi" %>
	
	//値を取得
	frmNyuryoku.hidPhase.value=1;
	frmNyuryoku.hidExeFlg.value=1;
	return true;
}

//削除ボタン押下時データ処理
function afSakujyoChk()
{
	//削除確認
	<% csAskDel "frmNyuryoku.hidJi" %>
	
	//値を取得
	frmNyuryoku.hidPhase.value=1;
	frmNyuryoku.hidExeFlg.value=2;
	return true;
}

<% call csFuncToHankaku %>
<% call csFuncIsCode %>


//-->
</script>
</head>

<%
	
'◆ 変数宣言 ◆
Dim aglngKigyoCd			'引継企業CD
Dim agintTenpoKbn			'店舗区分
	
Dim agstrTenpoDataTbl()		'店舗名
Dim agintTenpoDataCnt		'店舗名・件数

Dim agstrTokuisakiDataTbl()	'得意先
Dim agintTokuisakiDataCnt	'得意先・件数
	
Dim agintPhase				'フェイズ【0:登録 1:更新】
Dim agintExeFlg				'実行フラグ【0:登録 1:更新 2:削除 99:未実行】

Dim aglngDenpyoNo			'伝票番号
Dim agstrY					'年
Dim agstrM					'月
Dim agstrD					'日
Dim agstrY_U				'年
Dim agstrM_U				'月
Dim agstrD_U				'日
Dim agstrJ					'時
Dim agstrF					'分
Dim aglngTenpoCd			'店舗CD
Dim agstrTenpoNm			'店舗名
Dim aglngTokuCd				'得意先CD
Dim aglngKyakusu			'客数
Dim aglngKingaku			'売掛金額	

Dim agstrSysDate			'システム日付
Dim agstrSql				'SQL文

Const PHASE_ADD = 0			'登録フェイズ
Const PHASE_UPD = 1			'更新フェイズ

	
	'メイン
	call asMain


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	
	'◆ データを変数に格納 ◆
	aglngKigyoCd = Request("hidKigyoCd")		'企業CD
	agintTenpoKbn = Request("hidTenpoKbn")		'店舗区分

	agintPhase = cint(Request("hidPhase"))		'フェイズ	
	agintExeFlg = cint(Request("hidExeFlg"))	'実行フラグ
	
	aglngDenpyoNo = Request("txtDenpyoNoU")		'伝票番号
	agstrY = Request("Taisho_Year")				'年
	agstrM = Request("Taisho_Month")			'月
	agstrD = Request("Taisho_Day")				'日
	agstrY_U = Request("Taisho_YearU")			'年
	agstrM_U = Request("Taisho_MonthU")			'月
	agstrD_U = Request("Taisho_DayU")			'日
	agstrJ = Request("hidJi")					'時
	agstrF = Request("hidFun")					'分
	
	if (agintTenpoKbn = "0") then
		aglngTenpoCd = Request("selTenpo")		'店舗CD
	else
		aglngTenpoCd = Request("selTenpoU")		'店舗CD
	end if
	
	agstrTenpoNm = Request("hidTenpoNm")		'店舗名
	aglngTokuCd  = Request("selTokuisakiU")		'得意先CD
	aglngKyakusu = Request("hidKyakusu")		'客数
	aglngKingaku = Request("hidKingaku")		'売掛金額
	
	
	'システム日付取得(yyyy/mm/dd)
	agstrSysDate = left(cfSetDatetime(),10)
	
	'◆ メイン処理 ◆
	'実行フラグが「99:未実行」以外の場合
	if agintExeFlg <> 99 then
		'実行処理
		
		if Not afExecuteDone() then exit sub
		call asKoushinHTML
	else
		
		'◆ データを配列に格納 ◆
		'店舗マスタ
		if Not (afGetTenpo()) then exit sub
		
		'店舗マスタ
		if Not (afGetTokuisaki()) then exit sub
	
		'入力画面表示
		call asNyuryokuHTML	
	end if
	
end sub
%>


<%
Sub asNyuryokuHTML()
'************************************************************************
'*  関数名　　: Sub asNyuryokuHTML() 
'*  版数　　　: 001
'*  機能概要　: 入力画面表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************
	
Dim apintIdx			'ループカウンタ
Dim aplngIdxT			'ループカウンタ(店舗データ)
Dim apstrOnload			'ｵﾝﾛｰﾄﾞ時ｊａｖａ

Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ

Dim apstrHyojiY			'表示年
Dim apstrHyojiM			'表示月
Dim apstrHyojiD			'表示日

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = left(agstrSysDate,4)
	
	'初期表示の日付セット
	if (Request("hidErrFlg") = "1") then
		apstrHyojiY = agstrY_U
		apstrHyojiM = agstrM_U
		apstrHyojiD = agstrD_U
	else
		apstrHyojiY = agstrY
		apstrHyojiM = agstrM
		apstrHyojiD = agstrD
	end if
	
	'HTML文作成
	%>
	
	<%'登録の場合%>
	<%if agintPhase = PHASE_ADD then
		apstrOnload = "afGetYoubi();frmNyuryoku.txtDenpyoNoU.focus();"
	else 
		apstrOnload = "frmNyuryoku.hidJi.focus();"
	end if
	%>

<body onload="<%=apstrOnload%>">	
	<center>
	<form action="update.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
	
	<table width="780px" align="center" border="1" cellspacing="1" cellpadding="1" 
		   bordercolor		="<% = GC_TABLE_BORDERCOLOR %>" 
		   bordercolordark	="<% = GC_TABLE_BORDERCOLORDARK %>" 
		   bordercolorlight	="<% = GC_TABLE_BORDERCOLORLIGHT %>">
		   
		<!--見出し部-->
		<tr height="22px" bgcolor="<% = GC_TABLE_TITLE %>">
			<td nowrap width="65" align="center">
				<font color="white">伝票番号</font>
			</td>
			<td nowrap width="230px" align="center">
				<font color="white">売上日</font>
			</td>
			<td nowrap width="100px" align="center">
				<font color="white">売上時間</font>
			</td>
			<td nowrap width="110px" align="center">
				<font color="white">店舗名</font>
			</td>
			<td nowrap width="110px" align="center">
				<font color="white">得意先名</font>
			</td>
			<td nowrap width="30px" align="center">
				<font color=white>客数</font>
			</td>
			<td nowrap width="55px" align="center">
				<font color=white>売掛金額</font>
			</td>
				
			<td nowrap width="40px" align="center" bgcolor="<% = GC_TABLE_FIELD %>" rowspan=2>
			<%'登録%>
			<%if agintPhase = PHASE_ADD then%>
				<input type="button" value="登録" style="HEIGHT: 22px; WIDTH: 40px"
					name="btnTouroku" onclick="if(afTourokuChk()){frmNyuryoku.submit();}">
		
			<%'更新・削除%>
			<%else%>
				<input type="button" value="更新" style="HEIGHT: 22px; WIDTH: 40px"
					name="btnKousin" onclick="if(afKousinChk()){frmNyuryoku.submit();}"><br>
				<input type="button" value="削除" style="HEIGHT: 22px; WIDTH: 40px"
					name="btnSakujyo" onclick="if(afSakujyoChk()){frmNyuryoku.submit();}">
			<%end if%>
			</td>
		</tr>
		
		<!--明細部-->
		<tr bgcolor="<% = GC_TABLE_FIELD %>" height="22px">
			<!--伝票番号-->
			<% if agintPhase = PHASE_ADD then '登録%>
				<td nowrap>
					<INPUT type="text" name="txtDenpyoNoU" style="WIDTH: 65px;text-align:right" maxlength=8  
						   value="<% = aglngDenpyoNo %>">
				</td>
			<% else '更新・削除%>
				<td nowrap align="right">
					<% = aglngDenpyoNo %>
					<input type="hidden" name="txtDenpyoNoU" value="<% = aglngDenpyoNo %>">
				</td>
			<% end if %>
			
			<!--売上日-->
			<% if agintPhase = PHASE_ADD then '登録%>
				<td nowrap width="230px">
					<!--年From-->
					<select size="1" name="Taisho_YearU" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi();">
					<%
					for aplngIdx = aplngYear_First to  aplngYear_Last
						
						if aplngIdx = cint(apstrHyojiY) then %>
							<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
						end if			
					next 
					%>
					</select>
					年
			
					<!--月From-->
					<select size="1" name="Taisho_MonthU" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
					<%
					for aplngIdx = 1 to  12
		
						if aplngIdx = cint(apstrHyojiM) then %>
							<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
						end if
					next 
					%>
					</select>
					月
			
					<!--日From-->
					<select size="1" name="Taisho_DayU" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
					<%
					for aplngIdx = 1 to  31
						if aplngIdx = cint(apstrHyojiD) then	%>
							<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
						end if			
					next 
					%>
					</select>
					日
					<FONT id="Yobi"></FONT>
				
				</td>
				
			<% else '更新・削除 %>
				<td nowrap width="230px" align="center">
					<% = cfFormatDate(agstrY,agstrM,agstrD) %>
					<input type="hidden" name="Taisho_YearU" value="<% = agstrY %>">	
					<input type="hidden" name="Taisho_MonthU" value="<% = agstrM %>">	
					<input type="hidden" name="Taisho_DayU" value="<% = agstrD %>">		
				</td>
				
			<%end if%>
			
			<!--売上時間-->
			<td nowrap>
				<select size="1" name="hidJi" style="WIDTH:40px">
				<% for apintIdx = 0 to 23 %>
					<% if (apintIdx = cint(agstrJ)) then %>
						<option value="<% = right("00" & apintIdx,2) %>" selected><% =right("00" & apintIdx,2) %></option>
					<% else %>
						<option value="<% = right("00" & apintIdx,2) %>"><% =right("00" & apintIdx,2) %></option>
					<% end if %>
				<% next %>
				
				</select>時
				
				<select size="1" name="hidFun" style="WIDTH:40px">
				<% for apintIdx = 0 to 59 %>
					<% if (apintIdx = cint(agstrF)) then %>
						<option value="<% = right("00" & apintIdx,2) %>" selected><% =right("00" & apintIdx,2) %></option>
					<% else %>
						<option value="<% = right("00" & apintIdx,2) %>"><% =right("00" & apintIdx,2) %></option>
					<% end if %>
				<% next %>
				</select>分
				
			</td>
			
			<!--店舗名-->
			<td nowrap>
				<% if (agintPhase = PHASE_ADD) and (agintTenpoKbn = "1") then %>

					<SELECT name="selTenpoU" style="WIDTH: 110px">
			
					<% for apintIdx= 0 to agintTenpoDataCnt - 1 %>

						<% if (clng(agstrTenpoDataTbl(0,apintIdx)) = clng(aglngTenpoCd)) then %>
							<option value="<% = agstrTenpoDataTbl(0,apintIdx) %>" selected><% = agstrTenpoDataTbl(1,apintIdx) %></option>					
						<% else	%>
							<option value="<% = agstrTenpoDataTbl(0,apintIdx) %>"><% = agstrTenpoDataTbl(1,apintIdx) %></option>
						<% end if%>

					<% next	%>
				
					</SELECT>

				<% else %>
					<% = agstrTenpoNm %>
					<input type="hidden" name="selTenpoU" value="<% = aglngTenpoCd %>">

				<% end if %>

			</td>

			<!--得意先名-->
			<td nowrap align="center">
				<SELECT name="selTokuisakiU" style="WIDTH: 110px">
				<% for apintIdx= 0 to agintTokuisakiDataCnt - 1 %>

					<% if (clng(agstrTokuisakiDataTbl(0,apintIdx)) = clng(aglngTokuCd)) then %>
						<option value="<% = agstrTokuisakiDataTbl(0,apintIdx) %>" selected><% = agstrTokuisakiDataTbl(1,apintIdx) %></option>

					<% else	%>
						<option value="<% = agstrTokuisakiDataTbl(0,apintIdx) %>"><% = agstrTokuisakiDataTbl(1,apintIdx) %></option>

					<% end if%>
					
				<% next	%>
				</SELECT>
			</td>
			
			<!--客数-->
			<td nowrap>
				<INPUT type="text" name="hidKyakusu" style="WIDTH: 30px;text-align:right"  maxlength=3
					value="<%= aglngKyakusu %>">
			</td>
			
			<!--売掛金額-->
			<td nowrap>
				<INPUT type="text" name="hidKingaku" style="WIDTH: 55px;text-align:right"  maxlength=6 
					value="<%= aglngKingaku %>">
			</td>
			
	</tr>		
	</table>

	<input type="hidden" name="hidKigyoCd"		value="<% = aglngKigyoCd %>">				<!--企業CD-->
	<input type="hidden" name="hidTenpoKbn"		value="<% = agintTenpoKbn %>">				<!--店舗区分-->
	<input type="hidden" name="selTenpo"		value="<% = Request("selTenpo") %>">		<!--店舗CD-->
	<input type="hidden" name="hidTenpoNm"		value="<% = agstrTenpoNm %>">				<!--店舗名-->
	<input type="hidden" name="selTokuisaki"	value="<% = Request("selTokuisaki") %>">	<!--得意先CD-->
	<input type="hidden" name="txtDenpyoNo"		value="<% = Request("txtDenpyoNo") %>">		<!--伝票番号-->

	<input type="hidden" name="Taisho_Year"		value="<% = agstrY %>">						<!--年-->
	<input type="hidden" name="Taisho_Month"	value="<% = agstrM %>">						<!--月-->
	<input type="hidden" name="Taisho_Day"		value="<% = agstrD %>">						<!--日-->
	
	<input type="hidden" name="hidPhase"		value="">									<!--フェイズ-->
	<input type="hidden" name="hidExeFlg"		value="">									<!--実行フラグ-->

	<input type="hidden" name="hidSysDate"		value="<% = agstrSysDate %>">				<!--システム日付-->

	</form>
	</center>
</body>

</html>
	
<%	
End Sub
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新後処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>

<body onload="frmMeisai.submit();
			  frmMeisai.action='update.asp';frmMeisai.target='fraUpdate';frmMeisai.submit();">	
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidKigyoCd"		value="<% = aglngKigyoCd %>">				<!--企業CD-->
		<input type="hidden" name="hidTenpoKbn"		value="<% = agintTenpoKbn %>">				<!--店舗区分-->
		<input type="hidden" name="selTenpo"		value="<% = Request("selTenpo") %>">		<!--店舗CD-->
		<input type="hidden" name="hidTenpoNm"		value="<% = agstrTenpoNm %>">				<!--店舗名-->
		<input type="hidden" name="selTokuisaki"	value="<% = Request("selTokuisaki") %>">	<!--得意先CD-->
		<input type="hidden" name="txtDenpyoNo"		value="<% = Request("txtDenpyoNo") %>">		<!--伝票番号-->
		<input type="hidden" name="Taisho_Year"		value="<% = agstrY %>">						<!--年-->
		<input type="hidden" name="Taisho_Month"	value="<% = agstrM %>">						<!--月-->
		<input type="hidden" name="Taisho_Day"		value="<% = agstrD %>">						<!--日-->
		<input type="hidden" name="hidPhase"		value="0">									<!--フェイズ(0:登録)-->
		<input type="hidden" name="hidExeFlg"		value="99">									<!--実行フラグ(99：未実行)-->
	</form>
</body>
</html>
	
<%	
End Sub
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTenpo = false
	
	'企業仕入先マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗CD, M_店舗.店舗名称 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " and M_店舗.店舗区分 = 0" _
			 & "ORDER BY M_店舗.店舗CD"

	select case cfMkArraySearchData(agstrSql,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'エラー
		call asErrorHTML("データベースエラー(管理者に問い合わせてください)")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML("店舗マスタに必要なデータが存在しませんでした")
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo = true
End function
%>

<%
function afGetTokuisaki()
'************************************************************************
'*  関数名　　: function afGetTokuisaki() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の得意先データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTokuisaki = false
	
	'企業仕入先マスタからデータ取得
	agstrSql = "SELECT M_得意先.得意先CD, M_得意先.得意先名称 " _
			 & "FROM M_得意先 " _
			 & "WHERE M_得意先.企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY M_得意先.得意先CD"

	select case cfMkArraySearchData(agstrSql,agintTokuisakiDataCnt,agstrTokuisakiDataTbl,True)
	case SQL_NG
	'エラー
		call asErrorHTML("データベースエラー(管理者に問い合わせてください)")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML("得意先マスタに必要なデータが存在しませんでした")
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTokuisaki = true
	
End function
%>


<%
function afExecuteDone()
'************************************************************************
'*  関数名　　    : function afExecuteDone()
'*  版数　　　    : 001
'*  機能概要　    : 実行処理
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************
	
'◆ 変数宣言 ◆
Dim apstrDate
Dim apstrTime
Dim apTemp
Dim apintRecCnt	'更新レコード件数
	
	on Error Resume next

	afExecuteDone = false
	
	
	'①データベース接続
	if not(cfConnectDatabase()) then
		call asErrorHTML("データベースエラー(管理者に問い合わせてください)")
		exit function
	end if

	
	apstrDate = cfFormatDate(agstrY_U,agstrM_U,agstrD_U)
	apstrTime = agstrJ & ":" & agstrF
	
	
	'②該当データチェック
	agstrSql = "SELECT 請求番号 " _
			 & "FROM C_売掛F " _
			 & "WHERE 企業CD = " & aglngKigyoCd & " " _
			 & "And   伝票番号 = " & aglngDenpyoNo & " " _
 			 & "AND	  店舗CD = " & aglngTenpoCd & "" _
			 & "And   売上日 = '" & apstrDate & "'"

			 
	select case cfGetSearchData(agstrSql,apTemp,false)
	case SQL_NG
	'エラー
		call asErrorHTML("データベースエラー(管理者に問い合わせてください)")
		exit function
	case SQL_DATA_NONE
	'検索データなし
		if (agintExeFlg <> 0) then '＜更新・削除＞

			call asErrorHTML("伝票番号「" & aglngDenpyoNo & "」・売上日「" & apstrDate & "」・店舗「" & aglngTenpoCd & "」のデータは<br>ユーザーにより既に削除されています")
			exit function
		end if
		
	case SQL_SUCCESS
	'検索データあり
		if (agintExeFlg = 0) then '＜登録＞
			call asErrorHTML2("伝票番号「" & aglngDenpyoNo & "」・売上日「" & apstrDate & "」・店舗「" & aglngTenpoCd & "」のデータは<br>既に登録済みです")			
			exit function
		else
			if (apTemp <> "0") then
				call asErrorHTML2("伝票番号「" & aglngDenpyoNo & "」・売上日「" & apstrDate & "」・店舗「" & aglngTenpoCd & "」のデータは<br>すでに締処理が行われているので入力できません")
				exit function
			end if
		end if
	end select

	apTemp = ""
	
	'③請求締チェック
	agstrSql = "SELECT M_得意先.締日 " _
			 & "FROM C_請求締F " _
			 & "INNER JOIN M_得意先 ON " _
			 & "C_請求締F.企業CD = M_得意先.企業CD " _		
			 & "AND C_請求締F.得意先CD = M_得意先.得意先CD " _		
			 & "WHERE C_請求締F.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  C_請求締F.得意先CD = " & aglngTokuCd & " " _
			 & "AND	  C_請求締F.締日 >= '" & apstrDate & "'"
			 			
			 			 
	select case cfGetSearchData(agstrSql,apTemp,false)
	case SQL_NG
	'エラー
		call asErrorHTML("データベースエラー(管理者に問い合わせてください)")
		exit function
	case SQL_DATA_NONE
		
	case SQL_SUCCESS
	'検索データあり
		if (apTemp <> "0") and (agintExeFlg <> 2) then'＜登録・更新＞
			call asErrorHTML2("得意先「" & aglngTokuCd & "」・「" & left(apstrDate,4) & "年" & mid(apstrDate,6,2) & "月」分は<br>すでに締処理が行われているので入力できません")
			exit function
		end if
	end select


'↓おそらくこのチェックはいらないはず（売掛PGが全部出来てからテストして確認） 2001/11/01
	'④入金チェック
'	agstrSql = "SELECT C_入金F.企業CD " _
'			 & "FROM   C_入金F " _
'			 & "WHERE  C_入金F.企業CD = " & aglngKigyoCd & " " _
'			 & "AND	   C_入金F.店舗CD = " & aglngTenpoCd & " " _
'			 & "AND	   C_入金F.売掛伝票番号 = " & aglngDenpyoNo & " " _
'			 & "AND	   C_入金F.売上日 = '" & apstrDate & "'"
			 			 
'	select case cfGetSearchData(agstrSql,apTemp,false)
'	case SQL_NG
'	'エラー
'		call asErrorHTML("データベースエラー(管理者に問い合わせてください)")
'		exit function
'	case SQL_DATA_NONE
'		
'	case SQL_SUCCESS
'	'検索データあり
'		select case agintExeFlg
'		case 1'＜修正＞
'			call asErrorHTML2("伝票番号「" & aglngDenpyoNo & "」・売上日「" & apstrDate & "」・店舗「" & aglngTenpoCd & "」のデータは<br>既に入金済みなので更新出来ません")
'			exit function
'		
'		case 2'＜削除＞
'			call asErrorHTML2("伝票番号「" & aglngDenpyoNo & "」・売上日「" & apstrDate & "」・店舗「" & aglngTenpoCd & "」のデータは<br>既に入金済みなので削除出来ません")
'			exit function
'		end select
'		
'	end select


	objConn.begintrans


	'◆ 実行処理 ◆			
	'⑤SQL文作成
	select case agintExeFlg
	case 0
		'登録
		agstrSql = "Insert Into C_売掛F ( " _
				 & "企業CD,伝票番号,請求番号,店舗CD," _
				 & "売上日,売上時間,得意先CD," _
				 & "客数,売掛金額,ﾕｰｻﾞID,更新日付) " _
				 & "Values ( " _
				 & "" & aglngKigyoCd & "," & aglngDenpyoNo & ",0," & aglngTenpoCd & "," _
				 & "'" & apstrDate & "','" & apstrTime & "'," & aglngTokuCd & "," _
				 & "" & cfSetZero(aglngKyakusu) & "," & cfSetZero(aglngKingaku) & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "')"

	
	case 1
		'更新
		
		agstrSql = "Update C_売掛F Set " _
				 & "売上時間 = '" & apstrTime & "', " _
				 & "得意先CD = " & aglngTokuCd & ", " _
				 & "客数 = " & cfSetZero(aglngKyakusu) & ", " _
				 & "売掛金額 = " & cfSetZero(aglngKingaku) & ", " _
				 & "ﾕｰｻﾞID = '" & Session("LogonID") & "', " _
				 & "更新日付 = '" & cfSetDatetime() & "' " _
				 & "Where 企業CD = " & aglngKigyoCd & " " _
				 & "And   店舗CD = " & aglngTenpoCd & " " _
				 & "And   売上日 = '" & apstrDate & "' " _
			 	 & "And   伝票番号 = " & aglngDenpyoNo & ""		
		
	case 2
		'削除
			 
		agstrSql = "Delete From C_売掛F " _
				 & "Where 企業CD = " & aglngKigyoCd & " " _
				 & "And   店舗CD = " & aglngTenpoCd & " " _
				 & "And   売上日 = '" & apstrDate & "' " _
				 & "And   伝票番号 = " & aglngDenpyoNo & ""	
	end select
		
	'⑥SQL実行
	objConn.execute agstrSql,apintRecCnt


	'⑦ﾛｸﾞ出力
	if ERR.NUMBER = 0 then
		'成功
		call csInsLog(1,agstrSql,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,false)
	else
		'失敗
		call csInsLog(1,agstrSql,0,ERR.NUMBER,ERR.DESCRIPTION,false)
		
		select case agintExeFlg
		case 0
			'登録失敗
			call asErrorHTML("登録に失敗しました")
		case 1
			'更新失敗
			call asErrorHTML("更新に失敗しました")
		case 2
			'削除失敗
			call asErrorHTML("削除に失敗しました")
		end select  
		
		objconn.rollbacktrans
		
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if	

	'⑧ｺﾐｯﾄ
	objconn.committrans
	
	'⑨データベース接続解除
	call cfCloseDatabase	

	
	'◆ 戻り値セット ◆
	afExecuteDone = true
	
end function
%>


<%
Sub asErrorHTML(apstrMsg)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apstrMsg)
'*  版数　　　: 001
'*  機能概要　: エラー表示時のHTML文作成
'*  引数　　　: apstrMsg :エラーメッセージ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>

	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>

<%
Sub asErrorHTML2(apstrMsg)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apstrMsg)
'*  版数　　　: 001
'*  機能概要　: エラー表示時のHTML文作成
'*  引数　　　: apstrMsg :エラーメッセージ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>

	<body>
	<center>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td nowrap align="center">
				<form action="update.asp" method="post" target="fraUpdate" name=form1>
				<input type="hidden" name="hidKigyoCd"		value="<% = aglngKigyoCd %>">				<!--企業CD-->
				<input type="hidden" name="hidTenpoKbn"		value="<% = agintTenpoKbn %>">				<!--店舗区分-->
				<input type="hidden" name="selTenpo"		value="<% = Request("selTenpo") %>">		<!--店舗CD-->
				<input type="hidden" name="selTokuisaki"	value="<% = Request("selTokuisaki") %>">	<!--得意先CD-->
				<input type="hidden" name="txtDenpyoNo"		value="<% = Request("txtDenpyoNo") %>">		<!--伝票番号-->
				<input type="hidden" name="Taisho_Year"		value="<% = agstrY %>">						<!--年-->
				<input type="hidden" name="Taisho_Month"	value="<% = agstrM %>">						<!--月-->
				<input type="hidden" name="Taisho_Day"		value="<% = agstrD %>">						<!--日-->
				
				<input type="hidden" name="Taisho_YearU"	value="<% = agstrY_U %>">					<!--年-->
				<input type="hidden" name="Taisho_MonthU"	value="<% = agstrM_U %>">					<!--月-->
				<input type="hidden" name="Taisho_DayU"		value="<% = agstrD_U %>">					<!--日-->

				<input type="hidden" name="txtDenpyoNoU"	value="<% = aglngDenpyoNo %>">				<!--伝票番号-->
				<input type="hidden" name="hidJi"			value="<% = agstrJ %>">						<!--時-->
				<input type="hidden" name="hidFun"			value="<% = agstrF %>">						<!--分-->
				<input type="hidden" name="selTenpoU"		value="<% = aglngTenpoCd %>">				<!--店舗CD-->
				<input type="hidden" name="hidTenpoNm"		value="<% = agstrTenpoNm %>">				<!--店舗名-->
				<input type="hidden" name="selTokuisakiU"	value="<% = aglngTokuCd %>">				<!--得意先CD-->
				<input type="hidden" name="hidKyakusu"		value="<% = aglngKyakusu %>">				<!--客数-->
				<input type="hidden" name="hidKingaku"		value="<% = aglngKingaku %>">				<!--金額-->
				<input type="hidden" name="hidPhase"		value="<% = agintPhase %>">					<!--フェイズ(0:登録)-->
				<input type="hidden" name="hidExeFlg"		value="99">									<!--実行フラグ(99：未実行)-->
				<input type="hidden" name="hidErrFlg"		value="1">									<!--エラーフラグ-->
				
				<font color="red"><strong><% = apstrMsg %><strong></font><br>
				
				<input type="submit" value="戻る" style="HEIGHT: 22px; WIDTH: 40px" name="reset1">
			</form>
			</td>
		</tr>
		</table>
	
	</center>

	</body>
	</html>

<%
end sub
%>
