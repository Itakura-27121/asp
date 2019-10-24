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
'*  ファイル名	: search.asp
'*  版数			: 001
'*  機能概要		: 検索条件を表示
'*  備考			:
'*  更新履歴		: 2001/12/07 Ver 001 版数を001とする  by 山村
'*  更新履歴		: 2001/12/26 Ver 002 業者起動対応のため,gmr270を改造して使用  by 山村
'*  更新履歴		: 2009/02/26 Rev 9.2.26 閉店店舗対応 by 土井
'*  更新履歴		: 2013/05/13 Rev 13.5.13 未承認食材のオーダーブック登録対応 by 江崎
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

var subWin;

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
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

//-->
</script>

</head>

<%
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrTenpoNm						'所属店舗名
Dim agstrUserId							'ﾕｰｻﾞｰID

Dim agstrHacchuTbl()					'発注分類保存配列
Dim agintHacchuCnt						'発注分類保存配列・件数
Dim agstrTenpoTbl()						'店舗保存配列
Dim agintTenpoCnt						'店舗保存配列・件数
Dim agintError							'エラー処理コード
Dim apintI								'カウンタ
Dim agstrSql
Dim agintTenpoKbn						'店舗区分
Dim agblnTHResultFlg					'発注分類検索結果フラグ
Dim agblnGHResultFlg					'業態発注分類検索結果フラグ
Dim agblnTResultFlg						'店舗検索結果フラグ
Dim agblnGResultFlg						'業態検索結果フラグ
Dim agblnResultFlg						'検索結果フラグ
'*** 2001/11/21 add start takamatsu ***
Dim agintComType						'利用者区分
Dim agstrGyotaiHacchuTbl()				'業態発注分類保存配列
Dim agintGyotaiHacchuCnt				'業態発注分類保存配列・件数
Dim agstrGyotaiTbl()					'業態保存配列
Dim agintGyotaiCnt						'業態保存配列・件数
Dim agstrKigyoTbl()						'企業保存配列
Dim agintKigyoCnt						'企業保存配列・件数
'*** 2001/11/21 add end takamatsu ***
Dim agstrBaseDate


	call asMain()

	call csOpenTenpoSubWin()
	'call csOpenTenpoSubWinS()	'閉店店舗用を呼び出す by doi Rev 9.2.26

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 002
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/11/21 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	agstrTenpoNm = Session("wk_BrcName")
	agstrUserId  = Session("LogonID")

	'*** 2001/11/21 update start takamatsu ***
	agintComType = cstr(Session("wk_ComType")) '利用者区分
	'仕入先取得
	if not(afGetKigyoCd()) then
		call asErrorHTML
		exit sub
	end if
	if agintComType = CON_SIIRE then '【仕入先】
		agintTenpoKbn = "1"
	else
		'店舗マスタより店舗区分取得
		if Not (afGetTenpoKbn()) then
			call asErrorHTML
			exit sub
		end if
	end if

	'検索条件の業態データ取得
	if Not (afGetGyotai()) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の発注データ取得
	if Not (afGetHacchu()) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の業態発注データ取得
	if Not (afGetGyotaiHacchu()) then
		call asErrorHTML
		exit sub
	end if
	
	if agblnGHResultFlg=SQL_DATA_NONE and agblnTHResultFlg=SQL_DATA_NONE then
		agintError=2
		call asErrorHTML
		exit sub
	end if
	


	if agintComType = CON_SIIRE then '【仕入先】
		call csMoveArray(agstrKigyoTbl,cgintFirst)								'配列セット(企業)
		
		cgstrSecondValueNm	= "valTenpo"										'店舗リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtTenpo"										'店舗リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"										'店舗リスト企業毎カウント JAVA格納配列名
		call csMoveArray(agstrTenpoTbl,cgintSecond)								'配列セット(店舗)
		call csMakeSecondArray(agblnTResultFlg,agintKigyoCnt,0,0,1,2)			'Java配列セット
		call csResetSel
		
		cgstrThirdValueNm	= "valHacchu"										'発注分類リストボックスVALUE JAVA格納配列名
		cgstrThirdTextNm	= "txtHacchu"										'発注分類リストボックスTEXT JAVA格納配列名
		cgstrThirdCountNm	= "cntHacchu"										'発注分類リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrHacchuTbl,cgintThird)								'配列セット(発注分類)
		call csMakeThirdArray(agblnTHResultFlg,agintKigyoCnt,0,0,1,0,1,2,3)		'Java配列セット
		call csResetSel
		
		cgstrSecondValueNm	= "valGyotai"										'業態リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtGyotai"										'業態リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntGyotai"										'業態リスト企業毎カウント JAVA格納配列名
		call csMoveArray(agstrKigyoTbl,cgintFirst)								'配列セット(企業)
		call csMoveArray(agstrGyotaiTbl,cgintSecond)							'配列セット(業態)
		call csMakeSecondArray(agblnGResultFlg,agintKigyoCnt,0,0,1,2)			'Java配列セット
		call csResetSel
		
		cgstrThirdValueNm	= "valGyotaiHacchu"									'業態発注分類リストボックスVALUE JAVA格納配列名
		cgstrThirdTextNm	= "txtGyotaiHacchu"									'業態発注分類リストボックスTEXT JAVA格納配列名
		cgstrThirdCountNm	= "cntGyotaiHacchu"									'業態発注分類リスト業態毎カウント JAVA格納配列名
		call csMoveArray(agstrGyotaiHacchuTbl,cgintThird)						'配列セット(業態発注)
		call csMakeThirdArray(agblnGHResultFlg,agintKigyoCnt,0,0,1,0,1,2,3)		'Java配列セット
		call csResetSel
		
		call csChgSecondListValue()
		call csChgThirdListValue()
	else
		if agintTenpoKbn = "1" then
			cgstrSecondValueNm	= "valHacchu"									'発注分類リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm	= "txtHacchu"									'発注分類リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntHacchu"									'発注分類リスト店舗毎カウント JAVA格納配列名
			call csMoveArray(agstrTenpoTbl,cgintFirst)							'配列セット(店舗)
			call csMoveArray(agstrHacchuTbl,cgintSecond)						'配列セット(発注分類)
			call csMakeSecondArray(agblnTHResultFlg,agintTenpoCnt,0,0,1,2)		'Java配列セット
			call csResetSel
				
			cgstrSecondValueNm	= "valGyotaiHacchu"								'業態発注分類リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm	= "txtGyotaiHacchu"								'業態発注分類リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntGyotaiHacchu"								'業態発注分類リスト店舗毎カウント JAVA格納配列名
			call csMoveArray(agstrGyotaiTbl,cgintFirst)							'配列セット(業態)
			call csMoveArray(agstrGyotaiHacchuTbl,cgintSecond)					'配列セット(業態発注分類)
			call csMakeSecondArray(agblnGHResultFlg,agintGyotaiCnt,0,0,1,2)		'Java配列セット
			call csResetSel
				
			call csChgSecondListValue()
		end if
	end if
	
	'JAVA文作成
	call asEditJAVA
	'*** 2001/11/21 update end takamatsu ***

	'HTML作成
	call asMakeHTML
	
	
End Sub
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  更新履歴  : 2009/02/26 Rev 9.2.26 閉店店舗対応  by 土井
'*  更新履歴  : 2013/05/13 Rev 13.5.13 未承認食材のオーダーブック登録対応 by 江崎
'************************************************************************
%>

<body onload="asjLoadCookie();" onUnload="asWindowChk();">
	<table  height="100%" width="100%" align=center>
	<tr><td>
	<form action="list.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">

		<!--検索条件-->
		<table WIDTH="280px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>

		<!--表示件数-->
		<tr>
			<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font></td>
			<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>件</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
				<% if (agintTenpoKbn = "1") then '【本部】%>
					<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" onclick="reset();afInnerHTML();asWindowChk();asjLoadCookie();">
				
				<% else '【店舗】%>
					<INPUT type="reset" value="入力リセット" name=resClear style="WIDTH: 90px">
				<% end if %>
			</td></tr>
		<%if agintComType = CON_SIIRE then '【仕入先】%>
		<tr height=22>
		<!--企業名-->
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white">企業名</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
				<select name="selKigyoList" style="WIDTH:220px" onchange="afChangeKigyo();">
					<%call csMakeList(agstrKigyoTbl,0,1,agstrKigyoTbl(0,0),false,agintKigyoCnt)%>
				</select></td></tr>
		<% end if %>
	
		<!--検索条件-->
		<%if agintTenpoKbn = "1" then%>
		<tr height=22>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white">検索条件</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<%if agintComType = CON_SIIRE then '【仕入先】%>
				<input type="radio" value="1" name="rdoJyoken" id="idGyotai" onclick="rdoOrder.value=this.value;afChangeJyoken(1);">
					<label for="idGyotai">業態</label>
				<input type="radio" value="0" name="rdoJyoken" id="idTenpo" onclick="rdoOrder.value=this.value;afChangeJyoken(2);">
					<label for="idTenpo">店舗</label>
			<%else%>
				<input type="radio" value="1" name="rdoJyoken" id="idGyotai" onclick="rdoOrder.value=this.value;afChangeJyoken(3);">
					<label for="idGyotai">業態</label>
				<input type="radio" value="0" name="rdoJyoken" id="idTenpo" onclick="rdoOrder.value=this.value;afChangeJyoken(4);">
					<label for="idTenpo">店舗</label>
			<%end if%>
				<input type="hidden" name="rdoOrder" value="1" >
			</td></tr>
		<%end if%>
		<!--店舗名-->
		<%if agintTenpoKbn = "1" then%>
		<tr height=24>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white" id="idTenpoNm">業態名</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
				<select name="selTenpoList" style="WIDTH:220px" onchange="afChangeTenpo();" onfocus="afFocusTenpo();">
				<%call csMakeList(agstrGyotaiTbl,0,1,null,false,agintGyotaiCnt)%>
				</select></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center" id="idSearchTenpo"></td></tr>
		<%else%>
			<input type="hidden" name="selTenpoList" value="<%=agstrTenpoTbl(0,0)%>" >
			<input type="hidden" name="rdoOrder" value="0" >
		<% end if %>
		<!--発注分類-->
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white">発注分類</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
				<select name="selBunruiList" style="WIDTH: 220px" size=1>
				<% if (agintTenpoKbn <> "1") then '【店舗】
					  for apintI=0 to agintHacchuCnt-1%>
						<option value=<% = agstrHacchuTbl(1,apintI) %>><% = agstrHacchuTbl(2,apintI) %></option>
					<%next%>
				<% end if %>
				</select></td></tr>
		<tr height="22px">
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示データ</font></td>
			<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
				<input type="radio" name="cbxMaster" value="0" id="idZenSyokuzai" onclick="rdoSelect.value=this.value">
					<label for="idZenSyokuzai">全食材</label>
				<input type="radio" name="cbxMaster" value="1" id="idTouroku" onclick="rdoSelect.value=this.value">
					<label for="idTouroku">登録済</label>
				<input type="radio" name="cbxMaster" value="2" id="idMiTouroku"onclick="rdoSelect.value=this.value">
					<label for="idMiTouroku">未登録</label>
				<input type="hidden" name="rdoSelect" value="0"></td></tr>

<!-- add sta Rev 13.5.13 -->
<%
		if agintComType = CON_SIIRE then '【仕入先】
%>
		<tr height="22px">
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業未承認</font></td>
			<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
				<input type="radio" name="cbxApproval" id="idApprovalOff" value="0" onclick="rdoApproval.value=this.value">
					<label for="idApprovalOff">含まない</label>
				<input type="radio" name="cbxApproval" id="idApprovalOn" value="1" onclick="rdoApproval.value=this.value">
					<label for="idApprovalOn">含む</label>
				<input type="hidden" name="rdoApproval" value="0">
			</td>
		</tr>
<%
		End If
%>
<!-- add end Rev 13.5.13 -->

		</table></form></td></tr>
	
	</table>
	</body>
	</html>
<%
End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	end select
		
	afGetTenpoKbn = true
	
End function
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
'*  更新履歴　: 2001/04/23 Ver 001 版数を001とする  by 大谷
'*  更新履歴  : 2009/02/26 Rev 9.2.26 閉店店舗対応  by 土井
'************************************************************************
Dim xTo
Dim xToday
Dim xGatsudo
Dim xTemp
Dim xTempData()
Dim xSql

	afGetTenpo= false

	xToday = format(Now(),"yyyy/mm/dd")			'日付取得
	if agintComType = CON_SIIRE then 
		agstrBaseDate = xToday
	else
		'本日月度の最終日取得(決算日より求める)
		xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
		select case cfMkArraySearchData(xSql,xTemp,xTempData,true)
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
			agstrBaseDate = xToday
		case SQL_SUCCESS
			call csGetGetudo(xToday,xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
			call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),agstrBaseDate,xTo)
		end select
	end if
		
	if (agintTenpoKbn = "1") then '【本部】 
	
		'店舗マスタからデータ取得
		if agintComType = CON_SIIRE then '【仕入先】
		'仕入先
			agstrSql = "SELECT M_店舗Tmp.企業CD,M_店舗Tmp.店舗CD,M_店舗Tmp.店舗名称 FROM ("
			agstrSql = agstrSql & "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗 "
			agstrSql = agstrSql & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
			agstrSql = agstrSql & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
			agstrSql = agstrSql & "WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			agstrSql = agstrSql & "THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			agstrSql = agstrSql & "ELSE '9999/99/99' END)>='" & agstrBaseDate & "') M_店舗Tmp "
			agstrSql = agstrSql & "INNER JOIN M_企業仕入先 "
			agstrSql = agstrSql & "ON M_店舗Tmp.企業CD = M_企業仕入先.企業CD "
			agstrSql = agstrSql & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " "
			agstrSql = agstrSql & "ORDER BY M_店舗Tmp.企業CD,M_店舗Tmp.店舗CD"

'			agstrSql = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 "
'			agstrSql = agstrSql & "FROM M_店舗 INNER JOIN M_企業仕入先 "
'			agstrSql = agstrSql & "ON M_店舗.企業CD = M_企業仕入先.企業CD "
'			'閉店対応
'			agstrSql = agstrSql & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
'			agstrSql = agstrSql & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
'			agstrSql = agstrSql & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " "
'			'agstrSql = agstrSql & "AND M_店舗.店舗区分 = " & agintTenpoKbn & " "
'			agstrSql = agstrSql & "AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
'			agstrSql = agstrSql & "THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'			agstrSql = agstrSql & "ELSE '9999/99/99' END)>='" & agstrBaseDate & "' "
'			agstrSql = agstrSql & "ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
		else
			agstrSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
			agstrSql = agstrSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			agstrSql = agstrSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		    agstrSql = agstrSql & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			agstrSql = agstrSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			agstrSql = agstrSql & " ELSE '9999/99/99' END)>='" & agstrBaseDate & "'"
			agstrSql = agstrSql & " AND M_店舗.企業CD = " & aglngKigyoCd
			agstrSql = agstrSql & " ORDER BY M_店舗.店舗CD"
		end if
'	response.write agstrSql
		agblnTResultFlg=cfMkArraySearchData(agstrSql,agintTenpoCnt,agstrTenpoTbl,True)		 
		select case agblnTResultFlg
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 1
			exit function
		case SQL_SUCCESS

		end select
	else
		agintTenpoCnt = 1
		redim agstrTenpoTbl(1,0)
		agstrTenpoTbl(0,0) = aglngTenpoCd
		agstrTenpoTbl(1,0) = agstrTenpoNm
	end if
	
	afGetTenpo= true
	
End function
%>

<%
function afGetGyotai()
'************************************************************************
'*  関数名　　: function afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/21 Ver 001 版数を001とする  by 高松
'************************************************************************

	afGetGyotai= false
	
	'業態マスタからデータ取得
	if agintComType = CON_SIIRE then '【仕入先】
	'仕入先
		agstrSql = "SELECT M_業態.企業CD,M_業態.業態CD,M_業態.業態名称 " _
				 & "FROM M_業態 " _
				 & "ORDER BY M_業態.企業CD,M_業態.業態CD"
	else
		agstrSql = "SELECT M_業態.業態CD,M_業態.業態名称 " _
				 & "FROM M_業態 " _
				 & "WHERE M_業態.企業CD = " & aglngKigyoCd & " " _
				 & "ORDER BY M_業態.業態CD"
	end if
	
	agblnGResultFlg=cfMkArraySearchData(agstrSql,agintGyotaiCnt,agstrGyotaiTbl,True)		 
	select case agblnGResultFlg
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 5
		exit function
	case SQL_SUCCESS

	end select
	
	afGetGyotai= true
	
End function
%>

<%
function afGetHacchu()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 002
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/11/21 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*  　　　　　: 2003/03/03 Ver 003 M_発注分類をM_企業・M_店舗と紐付け  by 不老
'*  　　　　　: 2011/12/19 Ver 004 店舗別発注分類を取得時、閉店を加味するように修正  by 山村
'************************************************************************

	afGetHacchu = false
	
	'*** 2001/11/21 update start takamatsu ***
	'配送部門マスタからデータ取得
	if agintComType = CON_SIIRE then '【仕入先】
	'仕入先
'2003/03/03 EDIT_S
'		agstrSql = "SELECT M_発注分類.企業CD,M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(M_発注分類.発注分類CD)),4),M_発注分類.発注分類名称 "_
'					 & "FROM M_発注分類,M_企業仕入先 " _
'					 & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " AND " _
'					 & "M_企業仕入先.企業CD = M_発注分類.企業CD " _
'					 & "ORDER BY M_発注分類.企業CD,M_発注分類.店舗CD,M_発注分類.発注分類CD"
		agstrSql = "SELECT DISTINCT M_発注分類.企業CD,M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(M_発注分類.発注分類CD)),4),M_発注分類.発注分類名称 "_
					 & "FROM M_発注分類 " _
					 & "inner JOIN  M_企業仕入先 ON  M_発注分類.企業CD = M_企業仕入先.企業CD " _
					 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _					 
					 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _

			 		 & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " _
			 		 & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " _
					 & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd _
		     			 & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' " _
			 		 & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " _
			 		 & " ELSE '9999/99/99' END)>='" & agstrBaseDate & "'" _
					 & "ORDER BY M_発注分類.企業CD,M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(M_発注分類.発注分類CD)),4)"
'2003/03/03 EDIT_E					 
	else
		if (agintTenpoKbn = "1") then
		'本部
'2003/03/03 EDIT_S
'			agstrSql = "SELECT 店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
'					 & "WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4)"
			agstrSql = "SELECT DISTINCT M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
					 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
					 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
					 & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " ORDER BY M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4)"
'2003/03/03 EDIT_E	
		else
		'店舗
'2003/03/03 EDIT_S
'			agstrSql = "SELECT 店舗CD,発注分類CD,発注分類名称 FROM M_発注分類 " _
'					 & "WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd & " ORDER BY 店舗CD,発注分類CD"
			agstrSql = "SELECT DISTINCT M_発注分類.店舗CD,発注分類CD,発注分類名称 FROM M_発注分類 " _
					 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
					 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
					 & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " and M_発注分類.店舗CD = " & aglngTenpoCd & " ORDER BY M_発注分類.店舗CD,発注分類CD"
'2003/03/03 EDIT_E	
		end if
	end if
	'*** 2001/11/21 update end takamatsu ***
'	response.write agstrSql
	agblnTHResultFlg = cfMkArraySearchData(agstrSql,agintHacchuCnt,agstrHacchuTbl,True)
	select case agblnTHResultFlg
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
	'	agintError = 2
	'	exit function
	case SQL_SUCCESS

	end select
	
	afGetHacchu = true
	
End function
%>

<%
function afGetGyotaiHacchu()
'************************************************************************
'*  関数名　　: function afGetGyotaiHacchu() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態発注データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/21 Ver 001 版数を001とする  by 高松
'*  　　　　　: 2003/03/03 Ver 003 M_業態発注分類をM_企業・M_店舗と紐付け  by 不老
'************************************************************************

	afGetGyotaiHacchu = false
	
	'配送部門マスタからデータ取得
	if agintComType = CON_SIIRE then '【仕入先】
	'仕入先
'2003/03/03 EDIT_S	
'		agstrSql = "SELECT M_業態発注分類.企業CD,M_業態発注分類.業態CD,right('0000' + CONVERT(varchar,(M_業態発注分類.発注分類CD)),4),M_業態発注分類.発注分類名称 "_
'					 & "FROM M_業態発注分類,M_企業仕入先 " _
'					 & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " AND " _
'					 & "M_企業仕入先.企業CD = M_業態発注分類.企業CD " _
'					 & "ORDER BY M_業態発注分類.企業CD,M_業態発注分類.業態CD,M_業態発注分類.発注分類CD"
		agstrSql = "SELECT DISTINCT M_業態発注分類.企業CD,M_業態発注分類.業態CD,right('0000' + CONVERT(varchar,(M_業態発注分類.発注分類CD)),4),M_業態発注分類.発注分類名称 "_
					 & "FROM M_業態発注分類 " _
					 & "inner JOIN  M_企業仕入先 ON  M_業態発注分類.企業CD = M_企業仕入先.企業CD " _
					 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _					 
					 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
					 & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd  _
					 & "ORDER BY M_業態発注分類.企業CD,M_業態発注分類.業態CD,right('0000' + CONVERT(varchar,(M_業態発注分類.発注分類CD)),4)"
'2003/03/03 EDIT_E
	else
		if (agintTenpoKbn = "1") then
		'本部
'2003/03/03 EDIT_S
'			agstrSql = "SELECT 業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_業態発注分類 " _
'					 & "WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4)"
			agstrSql = "SELECT DISTINCT M_業態発注分類.業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_業態発注分類 " _
					 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
					 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
					 & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & " ORDER BY M_業態発注分類.業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4)"
'2003/03/03 EDIT_E	
		else
		'店舗
'2003/03/03 EDIT_S
'			agstrSql = "SELECT 業態CD,発注分類CD,発注分類名称 FROM M_業態発注分類 " _
'					 & "WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 業態CD,発注分類CD"
			agstrSql = "SELECT DISTINCT M_業態発注分類.業態CD,発注分類CD,発注分類名称 FROM M_業態発注分類 " _
					 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
					 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
					 & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd &  " ORDER BY M_業態発注分類.業態CD,発注分類CD"
'2003/03/03 EDIT_E	
		end if
	end if
	
	agblnGHResultFlg = cfMkArraySearchData(agstrSql,agintGyotaiHacchuCnt,agstrGyotaiHacchuTbl,True)
	select case agblnGHResultFlg
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
	'	agintError = 3
	'    exit function
	case SQL_SUCCESS

	end select
	
	afGetGyotaiHacchu = true
	
End function
%>

<%
function afGetKigyoCd()
'************************************************************************
'*  関数名　　: function afGetKigyoCd() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/21 Ver 001 版数を001とする  by 高松
'************************************************************************

	afGetKigyoCd = false
	
	if agintComType = CON_SIIRE then '【仕入先】
	'仕入先
		'企業仕入先マスタからデータ取得
		agstrSql = "SELECT M_企業仕入先.企業CD,M_企業.企業略称 " _
					 & "FROM M_企業仕入先,M_企業 " _
					 & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " AND " _
					 & "M_企業仕入先.企業CD = M_企業.企業CD " _
					 & "ORDER BY M_企業仕入先.企業CD"
				 
		agblnResultFlg = cfMkArraySearchData(agstrSql,agintKigyoCnt,agstrKigyoTbl,True)
		select case agblnResultFlg
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 4
			exit function
		case SQL_SUCCESS

		end select
	else
		agintKigyoCnt = 1
		redim agstrKigyoTbl(1,0)
		agstrKigyoTbl(0,0) = aglngKigyoCd
		agstrKigyoTbl(1,0) = Session("wk_ComName")
	end if
	
	afGetKigyoCd = true
	
End function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/21 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
dim apIdx               '添字
dim apIdy               '添字
dim apstrData           '

Call csGetCookie
Call csSetCookie

%>
<script Language="JavaScript">
<!--

var xIdx;										//添字
var xWkData;									//ＷＫ領域
var xStr;										//文字格納領域
var xTenpoKbn = <%=agintTenpoKbn%>;				//店舗区分
var xGyotaiCnt = <%=agintGyotaiCnt%>;			//業態件数
var xTenpoCnt = <%=agintTenpoCnt%>;				//店舗件数
var xaryGyotaiData = new Array(xGyotaiCnt);		//業態テーブル
var xaryTenpoData = new Array(xTenpoCnt);		//店舗テーブル
var xComType = <%=agintComType%>;				//利用者区分
var xKigyoCd									//企業CD
var xDate = <%=agstrBaseDate%>;
	
	//業態テーブル確保
	for (xIdx = 0; xIdx<=xGyotaiCnt; xIdx++){
		xaryGyotaiData[xIdx] = new Array(1);
	}
	<%
	for apIdx = 0 to 1 step 1
		for apIdy = 0 to agintGyotaiCnt - 1 step 1
			apstrData = agstrGyotaiTbl(apIdx,apIdy)
			%>
				xaryGyotaiData[<%=apIdx%>][<%=apIdy%>] = "<%=apstrData%>";
			<%
		next
	next
	%>
	
	//店舗テーブル確保
	for (xIdx = 0; xIdx<=xTenpoCnt ; xIdx++){
		xaryTenpoData[xIdx] = new Array(1);
	}
	<%
	for apIdx = 0 to 1 step 1
		for apIdy = 0 to agintTenpoCnt - 1 step 1
			apstrData = agstrTenpoTbl(apIdx,apIdy)
			%>
				xaryTenpoData[<%=apIdx%>][<%=apIdy%>] = "<%=apstrData%>";
			<%
		next
	next
	%>

//初期処理
function afInnerHTML()
{
	if (xTenpoKbn == "1"){
		if (xComType == "2"){
			afChangeJyoken(1);
		}else{
			afChangeJyoken(3);
		}
	}else{
		afChangeJyoken(5);
	}
}

function afChkSearch()
{
	if (frmKensaku.selBunruiList.value==""){
		alert("発注分類を選択してください");
		return false}
	frmKensaku.submit();
	return true;
}

function afSetselBunruiList(){
	var apintCnt;
	var apstrHacchuCd;
	
	if (xComType == "2"){
		frmKensaku.hidKigyoList.value = frmKensaku.selKigyoList.value;
	}
	frmKensaku.hidTenpoList.value = frmKensaku.selTenpoList.value;
	if (xTenpoKbn == "1"){
		frmKensaku.hidTenpoNm.value=frmKensaku.selTenpoList[frmKensaku.selTenpoList.selectedIndex].text;
	}
	frmKensaku.hidJyoken.value = frmKensaku.rdoOrder.value;
	

	return true;
}
	
//検索条件変更
function afChangeJyoken(apintFlg)
{
	asWindowChk();

	switch(Number(apintFlg)){
	case 1:
		csChgSecondListValue(frmKensaku.selTenpoList,frmKensaku.selKigyoList.selectedIndex,null,false,false,valGyotai,txtGyotai,cntGyotai,null,true);
		idTenpoNm.innerHTML="業態";
		idSearchTenpo.innerHTML="　";
		afChangeTenpo();
		break;
	case 2:
		csChgSecondListValue(frmKensaku.selTenpoList,frmKensaku.selKigyoList.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo,null,true);
		idTenpoNm.innerHTML="店舗";
		if (xComType==2){
			xKigyoCd = frmKensaku.selKigyoList.value 
		}else{
			xKigyoCd = <%=aglngKigyoCd%>
		}
		if (xTenpoKbn == "1"){
			sStr = "<INPUT type='button' value='店舗検索' name=btnSearchTenpo style='HEIGHT: 22px; WIDTH: 90px' onclick=csOpenTenpoOnlySubWinS('frmKensaku.selTenpoList',xKigyoCd,'<%=agstrBaseDate%>','undefined')>"
			idSearchTenpo.innerHTML = sStr;
		}else{
			idSearchTenpo.innerHTML="　";
		}
		afChangeTenpo();
		break;
	case 3:
		frmKensaku.selTenpoList.length = 0;
		frmKensaku.selTenpoList.length = Number(xGyotaiCnt);
		if (Number(xGyotaiCnt) > 0){
			for (xIdx=0;xIdx<=Number(xGyotaiCnt) - 1;xIdx++){
				frmKensaku.selTenpoList[xIdx].value = xaryGyotaiData[0][xIdx];
				frmKensaku.selTenpoList[xIdx].text = xaryGyotaiData[1][xIdx];
			}
		}
		idSearchTenpo.innerHTML="　";
		idTenpoNm.innerHTML="業態";
		afChangeTenpo();
		break;
	case 4:
		frmKensaku.selTenpoList.length = 0;
		frmKensaku.selTenpoList.length = Number(xTenpoCnt);
		if (Number(xTenpoCnt) > 0){
			for (xIdx=0;xIdx<=Number(xTenpoCnt) - 1;xIdx++){
				frmKensaku.selTenpoList[xIdx].value = xaryTenpoData[0][xIdx];
				frmKensaku.selTenpoList[xIdx].text = xaryTenpoData[1][xIdx];
			}
		}
		if (xComType==2){
			xKigyoCd = frmKensaku.selKigyoList.value 
		}else{
			xKigyoCd = <%=aglngKigyoCd%>
		}
		if (xTenpoKbn == "1"){
			sStr = "<INPUT type='button' value='店舗検索' name=btnSearchTenpo style='HEIGHT: 22px; WIDTH: 90px' onclick=csOpenTenpoOnlySubWinS('frmKensaku.selTenpoList',xKigyoCd,'<%=agstrBaseDate%>','undefined')>"
			idSearchTenpo.innerHTML = sStr;
		}else{
			idSearchTenpo.innerHTML="　";
		}
		idTenpoNm.innerHTML="店舗";
		afChangeTenpo();
		break;
	case 5:
		break;
	}
}

//企業変更
function afChangeKigyo()
{
	asWindowChk();
	
	if (xComType == "2"){
		switch (frmKensaku.rdoOrder.value){
		case "1":
			afChangeJyoken(1);
			break;
		case "0":
			afChangeJyoken(2);
			break;
		}
	}
}

//店舗・業態変更
function afChangeTenpo()
{
	if (xComType == "2"){
		if (frmKensaku.rdoOrder.value == "1"){
			csChgThirdListValue(frmKensaku.selBunruiList,frmKensaku.selKigyoList.selectedIndex,frmKensaku.selTenpoList.selectedIndex,null,false,false,false,valGyotaiHacchu,txtGyotaiHacchu,cntGyotaiHacchu,'');
		}else{
			csChgThirdListValue(frmKensaku.selBunruiList,frmKensaku.selKigyoList.selectedIndex,frmKensaku.selTenpoList.selectedIndex,null,false,false,false,valHacchu,txtHacchu,cntHacchu,'');
		}
	}else{
		if (frmKensaku.rdoOrder.value == "1"){
			csChgSecondListValue(frmKensaku.selBunruiList,frmKensaku.selTenpoList.selectedIndex,null,false,false,valGyotaiHacchu,txtGyotaiHacchu,cntGyotaiHacchu);
		}else{
			csChgSecondListValue(frmKensaku.selBunruiList,frmKensaku.selTenpoList.selectedIndex,null,false,false,valHacchu,txtHacchu,cntHacchu);
		}
	}
					
}

//店舗・業態にフォーカス移動
function afFocusTenpo()
{
	afChangeTenpo();
}


// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================

function asjSetCookie(){
var xValue;
	
	csSetCookie("gmf740DefaultKensu",frmKensaku.selHyoujiKensuList[frmKensaku.selHyoujiKensuList.selectedIndex].value);
	
	if (frmKensaku.rdoOrder.value == "1") {
		// 業態
		xValue = "0";
	} else {
		// 店舗
		xValue = "1";
	}
	csSetCookie("gmf740KensakuJoken",xValue);
	
	csSetCookie("gmf740HyojiData",frmKensaku.rdoSelect.value);
	
	if (xComType == "2"){
		csSetCookie("gmf740KigyoMisyonin",frmKensaku.rdoApproval.value);
	}

	
}

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================

function asjLoadCookie(){
var xValue;

	// 表示件数
	var apintKensu = csGetCookie("gmf740DefaultKensu");
	if (apintKensu=="") {
		apintKensu=10;
	}
	for (var apIdx = 0; apIdx < frmKensaku.selHyoujiKensuList.length; apIdx++) {
		if (frmKensaku.selHyoujiKensuList[apIdx].value == apintKensu) {
			frmKensaku.selHyoujiKensuList[apIdx].selected = true;
		} else {
			frmKensaku.selHyoujiKensuList[apIdx].selected = false;
		}
	}

	// 検索条件
	xValue = csGetCookie("gmf740KensakuJoken");
	if (xValue == "") {
		xValue = "0";
	}
	frmKensaku.rdoJyoken[xValue].checked = true;
	
	if (xValue == "1") {
		// 店舗
		frmKensaku.rdoOrder.value = "0";
	} else {
		// 業態
		frmKensaku.rdoOrder.value = "1";
	}
	
	if (xComType == "2"){
		if (xValue == "1") {
			afChangeJyoken(2);
		} else {
			afChangeJyoken(1);
		}
	} else {
		if (xValue == "1") {
			afChangeJyoken(4);
		} else {
			afChangeJyoken(3);
		}
	}
	
	// 表示データ
	xValue = csGetCookie("gmf740HyojiData");
	if (xValue == "") {
		xValue = "0";
	}
	frmKensaku.cbxMaster[xValue].checked = true;
	frmKensaku.rdoSelect.value = xValue;
	
	if (xComType == "2"){
		// 企業未承認
		xValue = csGetCookie("gmf740KigyoMisyonin");
		if (xValue == "") {
			xValue = "0";
		}
		frmKensaku.cbxApproval[xValue].checked = true;
		frmKensaku.rdoApproval.value = xValue;
	}

}

//-->
</script>
<%
End Sub
%>