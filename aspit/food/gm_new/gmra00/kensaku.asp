<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/08/19 Ver 3.8.19 GMR270をｺﾋﾟｰし新規作成  by 藤田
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

//発注分類のリストボックスをクリア
function asSelClear()
{

	frmKensaku.selHacchu[0].selected = true;
	for(var i = 1;i<= frmKensaku.selHacchu.length-1;i++){
		frmKensaku.selHacchu[i].selected = false;
	}		

}
-->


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
Dim agblnResultFlg						'発注分類検索結果フラグ
'*** 2001/11/21 add start takamatsu ***
Dim agintComType						'利用者区分
Dim agstrGyotaiHacchuTbl()				'業態発注分類保存配列
Dim agintGyotaiHacchuCnt				'業態発注分類保存配列・件数
Dim agstrGyotaiTbl()					'業態保存配列
Dim agintGyotaiCnt						'業態保存配列・件数
Dim agstrKigyoTbl()						'企業保存配列
Dim agintKigyoCnt						'企業保存配列・件数
'*** 2001/11/21 add end takamatsu ***

'---2001/12/26	miyagi----str
Dim agstrGyotaiFlg
Dim agstrTenpoFlg
Dim agstrHaccyuFlg
Dim agstrGHaccyuFlg
'-------------------------end

	call asMain()

	call csOpenTenpoSubWin()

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
Dim apintHaccyuFlg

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

	'-----2001/12/26 みやぎ 発注分類取得方法変更--str	
	'検索条件の発注データ取得
	if not (afGetHacchu()) then
		if agintError = 99 then
			call asErrorHTML
			exit sub
		end if
		apintHaccyuFlg = 1
	end if
	'検索条件の業態発注データ取得
	if not (afGetGyotaiHacchu()) then
		if agintError = 99 or apintHaccyuFlg = 1 then
			call asErrorHTML
			exit sub
		end if
	end if
	agintError = 0
	'-------------------------------------------end
	
	
	if agintComType = CON_SIIRE then '【仕入先】
		call csMoveArray(agstrKigyoTbl,cgintFirst)								'配列セット(企業)
		
		cgstrSecondValueNm	= "valTenpo"										'店舗リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtTenpo"										'店舗リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"										'店舗リスト企業毎カウント JAVA格納配列名
		call csMoveArray(agstrTenpoTbl,cgintSecond)								'配列セット(店舗)
		call csMakeSecondArray(agstrTenpoFlg,agintKigyoCnt,0,0,1,2)			'Java配列セット
		call csResetSel
		
		cgstrThirdValueNm	= "valHacchu"										'発注分類リストボックスVALUE JAVA格納配列名
		cgstrThirdTextNm	= "txtHacchu"										'発注分類リストボックスTEXT JAVA格納配列名
		cgstrThirdCountNm	= "cntHacchu"										'発注分類リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrHacchuTbl,cgintThird)								'配列セット(発注分類)
		call csMakeThirdArray(agstrHaccyuFlg,agintKigyoCnt,0,0,1,0,1,2,3)		'Java配列セット
		call csResetSel
		
		cgstrSecondValueNm	= "valGyotai"										'業態リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtGyotai"										'業態リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntGyotai"										'業態リスト企業毎カウント JAVA格納配列名
		call csMoveArray(agstrKigyoTbl,cgintFirst)								'配列セット(企業)
		call csMoveArray(agstrGyotaiTbl,cgintSecond)							'配列セット(業態)
		call csMakeSecondArray(agstrGyotaiFlg,agintKigyoCnt,0,0,1,2)			'Java配列セット
		call csResetSel
		
		cgstrThirdValueNm	= "valGyotaiHacchu"									'業態発注分類リストボックスVALUE JAVA格納配列名
		cgstrThirdTextNm	= "txtGyotaiHacchu"									'業態発注分類リストボックスTEXT JAVA格納配列名
		cgstrThirdCountNm	= "cntGyotaiHacchu"									'業態発注分類リスト業態毎カウント JAVA格納配列名
		call csMoveArray(agstrGyotaiHacchuTbl,cgintThird)						'配列セット(業態発注)
		call csMakeThirdArray(agstrGHaccyuFlg,agintKigyoCnt,0,0,1,0,1,2,3)		'Java配列セット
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
			call csMakeSecondArray(agstrHaccyuFlg,agintTenpoCnt,0,0,1,2)		'Java配列セット
			call csResetSel
				
			cgstrSecondValueNm	= "valGyotaiHacchu"								'業態発注分類リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm	= "txtGyotaiHacchu"								'業態発注分類リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntGyotaiHacchu"								'業態発注分類リスト店舗毎カウント JAVA格納配列名
			call csMoveArray(agstrGyotaiTbl,cgintFirst)							'配列セット(業態)
			call csMoveArray(agstrGyotaiHacchuTbl,cgintSecond)					'配列セット(業態発注分類)
			call csMakeSecondArray(agstrGHaccyuFlg,agintGyotaiCnt,0,0,1,2)		'Java配列セット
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
'************************************************************************
%>

	<!--HTML本文開始-->
	<body onUnload="asWindowChk();" onload="afInnerHTML();">

	
	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	
	<!--検索条件ヘッダ-->
	<table  height="100%" width="100%" align=center>
	<tr><td>

	<!--検索条件-->
	<table WIDTH="280px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>

	<!--表示件数-->
	<tr>
		<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
		<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKensu" style="WIDTH:45px">
				<option value=5>5</option>
				<option value=10 selected>10</option>
				<option value=15>15</option>
				<option value=20>20</option>
				<option value=25>25</option>
			</select>
			件
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
			<% if (agintTenpoKbn = "1") then '【本部】%>
				<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" 
			onclick="reset();afInnerHTML();">
			
			<% else '【店舗】%>
				<INPUT type="reset" value="入力リセット" name=resClear style="WIDTH: 90px">
			<% end if %>
		</td>
	</tr>
	
	<!--企業名-->
	<%if agintComType = CON_SIIRE then '【仕入先】%>
	<tr height=22>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">企業名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<select name="selKigyoList" style="WIDTH:220px" 
				onchange="afChangeKigyo();">
				<%call csMakeList(agstrKigyoTbl,0,1,agstrKigyoTbl(0,0),false,agintKigyoCnt)%>
			</select>
		</td>
	</tr>
	<% end if %>
	
	<!--検索条件-->
	
	<tr height=22>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
		<%if agintComType = CON_SIIRE then '【仕入先】%>
			<input type="radio" value="1" name="rdoJyoken" onclick="afChangeJyoken(1);" checked>業態
			<input type="radio" value="2" name="rdoJyoken" onclick="afChangeJyoken(2);">店舗
		<%else%>
			<%if agintTenpoKbn = "1" then%>
			<input type="radio" value="1" name="rdoJyoken" onclick="afChangeJyoken(3);" checked>業態
			<input type="radio" value="2" name="rdoJyoken" onclick="afChangeJyoken(4);">店舗
			<%else%>
			<input type="radio" value="1" name="rdoJyoken" onclick="afChangeJyoken(6);" checked>業態
			<input type="radio" value="2" name="rdoJyoken" onclick="afChangeJyoken(7);">店舗
			<%end if%>
		<%end if%>
		</td>
	</tr>
	
	
	
	<!--店舗名-->
	<%if agintTenpoKbn = "1" then%>
	<tr height=24>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white" id="idTenpoNm">業態名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			<select name="selTenpoList" style="WIDTH:220px" onchange="afChangeTenpo();" onfocus="afFocusTenpo();">
			<%call csMakeList(agstrGyotaiTbl,0,1,null,false,agintGyotaiCnt)%>
			</select>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center" id="idSearchTenpo"></td>
	</tr>
	<%else%>
		<input type="hidden" name="selTenpoList" value="<%=agstrGyotaiTbl(0,0)%>" >
	<% end if %>
	<!--発注分類-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">発注分類</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<!--<% 'if (agintTenpoKbn <> "1") then '【店舗】%>-->
		<%if agintTenpoKbn <> "1" then%>
			<div id="TenpoID">
		<% end if %>
			<select name="selHacchu" style="WIDTH: 220px" size=1>
				<OPTION selected value=0>選択なし</OPTION>
				<%for apintI = 0 to agintGyotaiHacchuCnt-1%>
					<option value=<% = agstrGyotaiHacchuTbl(1,apintI) %>><% = agstrGyotaiHacchuTbl(2,apintI) %></option>
				<%next%>
			</select>
		<%if agintTenpoKbn <> "1" then%>
			</div>
		<% end if %>
			<!--<% 'end if %>-->
		</td>
		
	</tr>
	
	<!--ﾌｫｰﾏｯﾄ-->
	
	<tr height=22>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">ﾌｫｰﾏｯﾄ</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
		<%if agintComType = CON_SIIRE then '【仕入先】%>
			<input type="radio" value="1" name="rdoFormat" onclick="afChangeFormat(1);">A4縦
			<input type="radio" value="2" name="rdoFormat" onclick="afChangeFormat(2);" checked>B4横
		<%else%>
			<%if agintTenpoKbn = "1" then%>
			<input type="radio" value="1" name="rdoFormat" onclick="afChangeFormat(1);">A4縦
			<input type="radio" value="2" name="rdoFormat" onclick="afChangeFormat(2);" checked>B4横
			<%else%>
			<input type="radio" value="1" name="rdoFormat" onclick="afChangeFormat(1);">A4縦
			<input type="radio" value="2" name="rdoFormat" onclick="afChangeFormat(2);" checked>B4横
			<%end if%>
		<%end if%>
		</td>
	</tr>

	</table>	
	
	</td>

	</tr>
	
	</table>	

	<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
	<INPUT type="hidden" name="hidUserId"  value=<% = agstrUserId %>>
	<INPUT type="hidden" name="hidSessionId"  value=<% = session.SessionID %>>
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value=0>
	<INPUT type="hidden" name="hidHakkoKbn"  value=0>
	<INPUT type="hidden" name="hidUpFlg"	 value=0>								
	<INPUT type="hidden" name="hidTenpoKbn"  value="<%=agintTenpoKbn%>">
	<INPUT type="hidden" name="hidTenpoNm"   value="<%=agstrTenpoNm %>">
	<INPUT type="hidden" name="hidMeisai">	
	<INPUT type="hidden" name="hidMeisaiCnt" value=0>	
	<INPUT type="hidden" name="hidJyokenKbn">
	<INPUT type="hidden" name="hidJyoken">
	<INPUT type="hidden" name="hidKigyoList">
	<INPUT type="hidden" name="hidTenpoList">
	<INPUT type="hidden" name="hidKigyoNm"	value="<%=agstrKigyoTbl(1,0)%>">
	<INPUT type="hidden" name="hidFormat"   value=2>
	</form>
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
'*  更新履歴　: 2001/12/26 Ver 002 企業仕入先をJOIN  by みやぎ
'************************************************************************

	afGetTenpo= false
	
	if (agintTenpoKbn = "1") then '【本部】 
	
		'店舗マスタからデータ取得
		if agintComType = CON_SIIRE then '【仕入先】
		'仕入先
			agstrSql = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 " _
					 & "FROM M_店舗 INNER JOIN VM_企業仕入先 ON M_店舗.企業CD = VM_企業仕入先.企業CD " _
					 & "WHERE VM_企業仕入先.仕入先CD = " & aglngKigyoCd & " " _
					 & "ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
		else
			agstrSql = "SELECT 0,'選択なし' " _
					 & "FROM M_企業 " _
					 & "WHERE M_企業.企業CD = " & aglngKigyoCd & " " _
			         & "UNION SELECT M_店舗.店舗CD,M_店舗.店舗名称 " _
					 & "FROM M_店舗 " _
					 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
					 & "ORDER BY 1 "
		end if
		
		agstrTenpoFlg = cfMkArraySearchData(agstrSql,agintTenpoCnt,agstrTenpoTbl,True)
		select case agstrTenpoFlg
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
		
		agstrTenpoFlg = SQL_SUCCESS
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
		if (agintTenpoKbn = "1") then
		'本部
			agstrSql = "SELECT 0,'選択なし' " _
					 & "FROM M_企業 " _
					 & "WHERE M_企業.企業CD = " & aglngKigyoCd & " " _
			         & "UNION SELECT M_業態.業態CD,M_業態.業態名称 " _
					 & "FROM M_業態 " _
					 & "WHERE M_業態.企業CD = " & aglngKigyoCd & " " _
					 & "ORDER BY 1 "
		else
		'店舗
			agstrSql = "SELECT M_業態.業態CD,M_業態.業態名称 FROM M_業態 " _
					 & "inner join M_店舗 on M_業態.企業CD = M_店舗.企業CD " _
					 & " and M_業態.業態CD = M_店舗.業態CD " _
					 & "WHERE M_業態.企業CD = " & aglngKigyoCd & " " _
					 & " and M_店舗.店舗CD = " & aglngTenpoCd & " ORDER BY M_業態.業態CD"
		end if
	end if
	
	agstrGyotaiFlg = cfMkArraySearchData(agstrSql,agintGyotaiCnt,agstrGyotaiTbl,True)
	select case agstrGyotaiFlg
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
					 & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd _
					 & "ORDER BY M_発注分類.企業CD,M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(M_発注分類.発注分類CD)),4)"
'2003/03/03 EDIT_E					 
	else
		if (agintTenpoKbn = "1") then
		'本部
'2003/03/03 EDIT_S		
'			agstrSql = "SELECT 店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
'					 & "WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4)"
'			agstrSql = "SELECT DISTINCT M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
'					 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
'					 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
'					 & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " ORDER BY M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4)"
			agstrSql = "SELECT DISTINCT 0,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
					 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
					 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
					 & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " GROUP BY right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 " _
			         & "UNION SELECT DISTINCT M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
					 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
					 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
					 & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " ORDER BY 1,2 " 
'2003/03/03 EDIT_E	
		else
		'店舗
'2003/03/03 EDITS
'			agstrSql = "SELECT 店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
'					 & "WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd & " ORDER BY 店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4)"
			agstrSql = "SELECT DISTINCT M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
					 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
					 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
					 & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " and M_発注分類.店舗CD = " & aglngTenpoCd & " ORDER BY M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4)"
'2003/03/03 EDIT_E
		end if
	end if
	'*** 2001/11/21 update end takamatsu ***
	
	agstrHaccyuFlg = cfMkArraySearchData(agstrSql,agintHacchuCnt,agstrHacchuTbl,True)
	select case agstrHaccyuFlg
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		exit function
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
'*  　　　　　: 2003/03/03 Ver 002 M_業態発注分類をM_企業・M_店舗と紐付け  by 不老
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
					 & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd _
					 & "ORDER BY M_業態発注分類.企業CD,M_業態発注分類.業態CD,right('0000' + CONVERT(varchar,(M_業態発注分類.発注分類CD)),4)"
'2003/03/03 EDIT_E
	else
		if (agintTenpoKbn = "1") then
		'本部
'2003/03/03 EDIT_S		
'			agstrSql = "SELECT 業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_業態発注分類 " _
'					 & "WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4)"
'			agstrSql = "SELECT DISTINCT M_業態発注分類.業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_業態発注分類 " _
'					 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
'					 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
'					 & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & " ORDER BY M_業態発注分類.業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4)"
			agstrSql = "SELECT DISTINCT 0,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_業態発注分類 " _
					 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
					 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
					 & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & " GROUP BY right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 " _
			         & "UNION SELECT DISTINCT M_業態発注分類.業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_業態発注分類 " _
					 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
					 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
					 & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & " ORDER BY 1,2 "
'2003/03/03 EDIT_E	
		else
		'店舗
'2003/03/03 EDIT_S		
'			agstrSql = "SELECT M_業態発注分類.業態CD,発注分類CD,発注分類名称 FROM M_業態発注分類 " _
'					 & "inner join (select * from M_店舗 where 店舗CD = " & aglngTenpoCd & ") as M_店舗 on " _
'					 & "M_業態発注分類.企業CD = M_店舗.企業CD and M_業態発注分類.業態CD = M_店舗.業態CD " _
'					 & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & " ORDER BY M_業態発注分類.業態CD,M_業態発注分類.発注分類CD"	
			agstrSql = "SELECT DISTINCT M_業態発注分類.業態CD,発注分類CD,発注分類名称 FROM M_業態発注分類 " _
					 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
					 & "inner JOIN  M_店舗 ON  M_業態発注分類.企業CD = M_店舗.企業CD AND M_業態発注分類.業態CD = M_店舗.業態CD " _
					 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
					 & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd  & " and M_店舗.店舗CD = " & aglngTenpoCd _
					 & "ORDER BY M_業態発注分類.業態CD,M_業態発注分類.発注分類CD"	
'2003/03/03 EDIT_E
		end if
	end if
	
	agstrGHaccyuFlg = cfMkArraySearchData(agstrSql,agintGyotaiHacchuCnt,agstrGyotaiHacchuTbl,True)
	select case agstrGHaccyuFlg
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 3
		exit function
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
'*  更新履歴　: 2001/12/26 Ver 002 名称ではなく略称に変更  by 宮城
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
		'agintKigyoCnt = 1
		'redim agstrKigyoTbl(1,0)
		'agstrKigyoTbl(0,0) = aglngKigyoCd
		'agstrKigyoTbl(1,0) = Session("wk_ComName")
		agstrSql = "SELECT " & aglngKigyoCd & ",M_企業.企業略称 " _
					 & "FROM M_企業 " _
					 & "WHERE M_企業.企業CD = " & aglngKigyoCd
				 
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
		top.location.href = "error.asp?errorCd=<% = agintError %>&apsql=<%=agstrSql%>";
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
'*  更新履歴　: 2002/03/11 Ver 1.1.0 店舗起動時に業態・店舗選択追加  by 宮城
'************************************************************************
dim apIdx               '添字
dim apIdy               '添字
dim apstrData           '
Dim apintI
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
	if (xComType == "2"){
			afChangeJyoken(1);
	}else{
		if (xTenpoKbn == "1")
			{afChangeJyoken(3);}else{afChangeJyoken(5);}
	}
}

function afSetselHacchu(){
	var apintCnt;
	var apstrHacchuCd;
	
	if (xComType == "2"){
		frmKensaku.hidKigyoList.value = frmKensaku.selKigyoList.value;
	}
	frmKensaku.hidTenpoList.value = frmKensaku.selTenpoList.value;
	if (xTenpoKbn == "1"){
		frmKensaku.hidTenpoNm.value=frmKensaku.selTenpoList[frmKensaku.selTenpoList.selectedIndex].text;
	}
	frmKensaku.hidJyoken.value = frmKensaku.hidJyokenKbn.value;
	
		
	apintCnt = 0;
			
	if (frmKensaku.selHacchu[0].selected){
		
		frmKensaku.hidMeisai.value = 0;
			
		if (frmKensaku.selHacchu.length == 1) {
			apintCnt = 1;
		}else{
			apintCnt = frmKensaku.selHacchu.length - 1;
		}
					
	}else{
		apstrHacchuCd = ""
		for(var i = 1;i<= frmKensaku.selHacchu.length-1;i++){
			if (frmKensaku.selHacchu[i].selected){
				apstrHacchuCd = apstrHacchuCd + frmKensaku.selHacchu[i].value;
				apintCnt = apintCnt + 1;
						
			}
		}		

		frmKensaku.hidMeisai.value = apstrHacchuCd;
	}

		
	if (apintCnt>100){
		alert("発注分類は100件以内で選択してください");
		return false;
		
	}else if (apintCnt==0){
		alert("発注分類を選択してください");
		return false;
		
	}else{
		frmKensaku.hidMeisaiCnt.value = apintCnt;
		return true;
		
	}
	return true;
}
	
//検索条件変更
function afChangeJyoken(apintFlg)
{
	switch(Number(apintFlg)){
	case 1:
		csChgSecondListValue(frmKensaku.selTenpoList,frmKensaku.selKigyoList.selectedIndex,null,false,false,valGyotai,txtGyotai,cntGyotai,null,true);
		frmKensaku.hidJyokenKbn.value = "1";
		idTenpoNm.innerHTML="業態";
		idSearchTenpo.innerHTML="　";
		afChangeTenpo();
		break;
	case 2:
		csChgSecondListValue(frmKensaku.selTenpoList,frmKensaku.selKigyoList.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo,null,true);
		frmKensaku.hidJyokenKbn.value = "2";
		idTenpoNm.innerHTML="店舗";
		if (xComType==2){
			xKigyoCd = frmKensaku.selKigyoList.value 
		}else{
			xKigyoCd = <%=aglngKigyoCd%>
		}
		if (xTenpoKbn == "1"){
			sStr = "<INPUT type='button' value='店舗検索' name=btnSearchTenpo style='HEIGHT: 22px; WIDTH: 90px' onclick=csOpenTenpoSubWin('frmKensaku.selTenpoList',xKigyoCd)>"
			idSearchTenpo.innerHTML = sStr;
		}else{
			idSearchTenpo.innerHTML="　";
		}
		afChangeTenpo();
		break;
	case 3:
		frmKensaku.hidJyokenKbn.value = "1";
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
		frmKensaku.hidJyokenKbn.value = "2";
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
			sStr = "<INPUT type='button' value='店舗検索' name=btnSearchTenpo style='HEIGHT: 22px; WIDTH: 90px' onclick=csOpenTenpoSubWin('frmKensaku.selTenpoList',xKigyoCd)>"
			idSearchTenpo.innerHTML = sStr;
		}else{
			idSearchTenpo.innerHTML="　";
		}
		idTenpoNm.innerHTML="店舗";
		afChangeTenpo();
		break;
	case 5:
		frmKensaku.hidJyokenKbn.value = "1";
		break;
	case 6:
		sStr = "<select name='selHacchu' style='WIDTH: 220px' size=1>"
		sStr = sStr + "<OPTION selected value=0>選択なし</OPTION>"
		<%for apintI=0 to agintGyotaiHacchuCnt-1%>
			sStr = sStr + "<option value=<% = agstrGyotaiHacchuTbl(1,apintI) %>><% = agstrGyotaiHacchuTbl(2,apintI) %></option>";
		<%next%>
		sStr = sStr + "</select>"
		TenpoID.innerHTML  = sStr;
		frmKensaku.hidJyokenKbn.value = "1";
		document.frmKensaku.selTenpoList.value=<%=agstrGyotaiTbl(0,0)%>;
		document.frmKensaku.hidTenpoNm.value='<%=agstrGyotaiTbl(1,0)%>';
		idTenpoNm.innerHTML="業態";
		break;
	case 7:
		sStr = "<select name='selHacchu' style='WIDTH: 220px' size=1>"
		sStr = sStr + "<OPTION selected value=0>選択なし</OPTION>"
		<%for apintI=0 to agintHacchuCnt-1%>
			sStr = sStr + "<option value=<% = agstrHacchuTbl(1,apintI) %>><% = agstrHacchuTbl(2,apintI) %></option>";
		<%next%>
		sStr = sStr + "</select>"
		TenpoID.innerHTML= sStr;
		frmKensaku.hidJyokenKbn.value = "2";
		document.frmKensaku.selTenpoList.value=<%=agstrTenpoTbl(0,0)%>;
		document.frmKensaku.hidTenpoNm.value='<%=agstrTenpoTbl(1,0)%>';
		idTenpoNm.innerHTML="店舗";
		break;
	}
}

//企業変更
function afChangeKigyo()
{
	
	if (xComType == "2"){
		frmKensaku.hidKigyoNm.value=frmKensaku.selKigyoList[frmKensaku.selKigyoList.selectedIndex].text;
		switch (frmKensaku.hidJyokenKbn.value){
		case "1":
			afChangeJyoken(1);
			break;
		case "2":
			afChangeJyoken(2);
			break;
		}
	}
}

//店舗・業態変更
function afChangeTenpo()
{
	if (xComType == "2"){
		if (frmKensaku.hidJyokenKbn.value == "1"){
			csChgThirdListValue(frmKensaku.selHacchu,frmKensaku.selKigyoList.selectedIndex,frmKensaku.selTenpoList.selectedIndex,null,false,false,true,valGyotaiHacchu,txtGyotaiHacchu,cntGyotaiHacchu,'');
		}else{
			csChgThirdListValue(frmKensaku.selHacchu,frmKensaku.selKigyoList.selectedIndex,frmKensaku.selTenpoList.selectedIndex,null,false,false,true,valHacchu,txtHacchu,cntHacchu,'');
		}
	}else{
		if (frmKensaku.hidJyokenKbn.value == "1"){
			csChgSecondListValue(frmKensaku.selHacchu,frmKensaku.selTenpoList.selectedIndex,null,false,true,valGyotaiHacchu,txtGyotaiHacchu,cntGyotaiHacchu);
		}else{
			csChgSecondListValue(frmKensaku.selHacchu,frmKensaku.selTenpoList.selectedIndex,null,false,true,valHacchu,txtHacchu,cntHacchu);
		}
	}
					
}

//店舗・業態にフォーカス移動
function afFocusTenpo()
{
	afChangeTenpo();
}

//フォーマット変更
function afChangeFormat(apintFlg)
{
	switch(Number(apintFlg)){
	case 1:
		frmKensaku.hidFormat.value = "1";
		break;
	case 2:
		frmKensaku.hidFormat.value = "2";
		break;
	}
					
}

//-->
</script>
<%
End Sub
%>