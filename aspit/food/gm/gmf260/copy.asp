<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : copy.asp
'*  版数　　　　　: 001
'*  機能概要　　　: オーダブックマスタの複写登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/01 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<HTML>
<HEAD><meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft FrontPage 4.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>
<%
Dim aglngGyosyaCd						'所属業者CD
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrTenpoNm						'所属店舗名
Dim agstrUserId							'ﾕｰｻﾞｰID
Dim agstrSessionID						'セッションID
Dim agintKidouFlg						'起動元フラグ
Dim agstrHacchuDataTbl()				'発注分類保存配列
Dim agintHacchuDataCnt					'発注分類保存配列・件数
Dim agstrGyotaiHacchuDataTbl()			'業態発注分類保存配列
Dim agintGyotaiHacchuDataCnt			'業態発注分類保存配列・件数
Dim agstrTenpoDataTbl()					'店舗保存配列
Dim agintTenpoDataCnt					'店舗保存配列・件数
Dim agstrGyotaiDataTbl()				'業態保存配列
Dim agintGyotaiDataCnt					'業態保存配列・件数
Dim agintError							'エラー処理コード
Dim agstrSql
Dim agblnResultFlg_H					'発注分類検索結果フラグ
Dim agblnResultFlg_GH					'発注分類検索結果フラグ
Dim agblnResultFlg_M					
Dim agblnResultFlg_K					

Dim agintCheckMoto						'複写元条件
Dim agintCheckSaki						'複写先条件
Dim aglngHaccyuMoto						'複写元発注CD
Dim aglngHaccyuSaki						'複写先発注CD
Dim aglngCodeMoto						'複写元店舗CDor業態CD
Dim aglngCodeSaki						'複写先店舗CDor業態CD
Dim agstrMotoTbl						'複写元使用ファイル名格納変数
Dim agstrSakiTbl						'複写先使用ファイル名格納変数
Dim agstrMotoKoumoku					'複写元使用項目名格納変数
Dim agstrSakiKoumoku					'複写先使用項目名格納変数

call main()


sub main()
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/11/26 Ver 001 版数を001とする  by 宮城
'************************************************************************

'セッションチェック
	if not cfSessionChk then exit sub
	
'★★★★★★★★フェイズ０	複写初期画面★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
select case request("hidphase") 
case "0"
	aglngKigyoCd = request("selKigyoList")
	aglngTenpoCd = Session("wk_BrcCD")
	agstrTenpoNm = Session("wk_BrcName")
	agstrUserId  = Session("LogonID")
	agstrSessionID	= session.SessionID				
		
	'検索条件の発注データ取得
	if Not (afGetHacchu()) then
		call asErrorHTML
		exit sub
	end if
	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if	
		
	'-----店舗第１階層
	call csMoveArray(agstrTenpoDataTbl,cgintFirst)						'配列セット(店舗)
	'-------------店舗第２階層
	cgstrSecondValueNm	= "valTenpoHacchu"								'発注分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtTenpoHacchu"								'発注分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpoHacchu"								'発注分類リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agstrHacchuDataTbl,cgintSecond)					'配列セット(店舗発注分類)
	call csMakeSecondArray(agblnResultFlg_H,agintTenpoDataCnt,0,0,1,2)	'Java配列セット
	call csResetSel
						
	'-----業態第１階層
	call csMoveArray(agstrGyotaiDataTbl,cgintFirst)						'配列セット(業態)
	'-------------業態第２階層
	cgstrSecondValueNm	= "valGyotaiHacchu"								'業態発注分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtGyotaiHacchu"								'業態発注分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntGyotaiHacchu"								'業態発注分類リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agstrGyotaiHacchuDataTbl,cgintSecond)				'配列セット(業態発注分類)
	call csMakeSecondArray(agblnResultFlg_GH,agintGyotaiDataCnt,0,0,1,2)	'Java配列セット
	call csResetSel
						
	'関数呼出
	call csChgSecondListValue()
				
	'HTML文作成
	call CopyHTML()
'★★★★★★★★フェイズ２	確認画面★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
case "2"
	call asKakuninHTML
'★★★★★★★★フェイズ１	複写登録実行★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
case else	
	agintCheckMoto = request("rdomoto")							'複写元 業態:0 店舗:1		
	agintCheckSaki = request("rdosaki")							'複写先 業態:0 店舗:1
	aglngHaccyuMoto = request("selMotoHaccyu")					'複写元発注CD
	aglngHaccyuSaki = request("selSakiHaccyu")					'複写先発注CD
	aglngCodeMoto = request("selMotoIchiran")					'複写元店舗CDor業態CD
	aglngCodeSaki	= request("selSakiIchiran")					'複写先店舗CDor業態CD
	aglngKigyoCd = request("selKigyoList")							'企業CD
	
	if agintCheckMoto = 0 then					'複写元業態選択時
		agstrMotoTbl = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
		agstrMotoKoumoku  = "業態CD"
	else										'複写元店舗選択時
		agstrMotoTbl = "M_ｵｰﾀﾞﾌﾞｯｸ"
		agstrMotoKoumoku  = "店舗CD"
	end if
	
	if agintCheckSaki = 0 then					'複写先業態選択時
		agstrSakiTbl = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
		agstrSakiKoumoku  = "業態CD"
	else										'複写先店舗選択時
		agstrSakiTbl = "M_ｵｰﾀﾞﾌﾞｯｸ"
		agstrSakiKoumoku = "店舗CD"
	end if
	
	if not(cfConnectDatabase) then		'データベース接続
		aginterror = SQL_NG
		call asErrorHTML				'接続エラー
		exit sub
	end if
	
	objConn.BeginTrans					'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	
	'既存データの削除
	agstrsql = "DELETE FROM " & agstrSakiTbl & " WHERE 企業CD = " & aglngKigyoCd & " " & _ 
			   "AND " & agstrSakiKoumoku & " = " & aglngCodeSaki & " AND 発注分類CD = " & aglngHaccyuSaki
	if cfExecSql(agstrSQL) = false then	
		objconn.rollbackTrans			'ロールバック
		aginterror = SQL_NG
		call asErrorHTML
		exit sub
	end if
	'複写元データを複写先へ
	agstrsql = "INSERT INTO " & agstrSakiTbl & " (企業CD," & agstrSakiKoumoku & ",発注分類CD,食材CD,優先順位,ﾕｰｻﾞID,更新日付) " & _
			   "SELECT 企業CD," & aglngCodeSaki & "," & aglngHaccyuSaki & ",食材CD,優先順位,'" & Session("LogonID") & "'" & _
			   ",'" & cfSetdatetime() & "' " & _
			   "FROM " & agstrMotoTbl & " WHERE 企業CD = " & aglngKigyoCd & " " & _
			   "AND " & agstrMotoKoumoku & " = " & aglngCodeMoto & " AND 発注分類CD = " & aglngHaccyuMoto
	if cfExecSql(agstrSQL) = false then	
		objconn.rollbackTrans			'ロールバック
		aginterror = SQL_NG
		call asErrorHTML
		exit sub
	end if
	objConn.CommitTrans					'ｺﾐｯﾄ
	call cfCloseDatabase				'接続解除
	
	aginterror = 99						'処理終了メッセージ
	call asErrorHTML									
	
end select
end sub

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ&業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/17 Ver 002 仕入先起動時対応版,業態も一緒に取得  by 宮城
'************************************************************************
Dim apstrSql

	afGetTenpo= false
	
	'店舗マスタからデータ取得(企業側起動時)
	agstrSql = "SELECT 店舗CD,店舗名称 " _
			 & "FROM M_店舗 " _
			 & "WHERE 企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY 店舗CD"
		
	'業態マスタからデータ取得(企業側起動時)		
	apstrSql = "SELECT 業態CD,業態名称 " _
			 & "FROM M_業態 " _
			 & "WHERE 企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY 業態CD"
	
	
	agblnResultFlg_M = cfMkArraySearchData(apstrSql,agintGyotaiDataCnt,agstrGyotaiDataTbl,True)
	select case agblnResultFlg_M
	case SQL_NG
	'エラー
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 5
		REDIM PRESERVE agstrGyotaiDataTbl(0,0)
	case SQL_SUCCESS
		agintError = 0
	end select
		
	agblnResultFlg_M = cfMkArraySearchData(agstrSql,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	select case agblnResultFlg_M
	case SQL_NG
	'エラー
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 4 + cint(agintError)
		if agintError = 9 then
			exit function
		else
			REDIM PRESERVE agstrTenpoDataTbl(0,0)
			agintError = SQL_SUCCESS
		end if
	case SQL_SUCCESS

	end select
	
	afGetTenpo= true
	
End function

function afGetHacchu()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗発注分類データ&業態発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/15 Ver 001 仕入先起動時対応版,業態発注分類データ取得  by 宮城
'*  更新履歴　: 2003/03/03 Ver 002 M_発注分類・M_業態発注分類をM_企業・M_店舗と紐付け  by 不老
'************************************************************************
Dim apstrsql

	afGetHacchu = false
	
'2003/03/03 EDIT_S	
'	agstrSql = "SELECT 店舗CD,発注分類CD,発注分類名称 FROM M_発注分類 " &  _ 
'			   "WHERE 企業CD = " & aglngKigyoCd
'		
'	apstrsql = "SELECT 業態CD,発注分類CD,発注分類名称 FROM M_業態発注分類 " &  _ 
'			   "WHERE 企業CD = " & aglngKigyoCd 
'
	agstrSql = "SELECT DISTINCT M_発注分類.店舗CD,発注分類CD,発注分類名称 FROM M_発注分類 " &  _ 
			   "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " & _
			   "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " & _
			   "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " " & _
			   "ORDER BY M_発注分類.店舗CD,発注分類CD"
		
	apstrsql = "SELECT DISTINCT M_業態発注分類.業態CD,発注分類CD,発注分類名称 FROM M_業態発注分類 " &  _ 
			   "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " & _
			   "inner JOIN  M_店舗 ON  M_業態発注分類.企業CD = M_店舗.企業CD AND M_業態発注分類.業態CD = M_店舗.業態CD " & _			   
			   "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & " " & _
			   "ORDER BY M_業態発注分類.業態CD,発注分類CD"
'2003/03/03 EDIT_E
	
	agblnResultFlg_GH = cfMkArraySearchData(apstrsql,agintGyotaiHacchuDataCnt,agstrGyotaiHacchuDataTbl,True)
	select case agblnResultFlg_GH
	case SQL_NG
	'エラー
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 6
		REDIM PRESERVE agstrGyotaiHacchuDataTbl(0,0)
	case SQL_SUCCESS
		agintError = 0
	end select
	
	agblnResultFlg_H = cfMkArraySearchData(agstrSql,agintHacchuDataCnt,agstrHacchuDataTbl,True)
	select case agblnResultFlg_H
	case SQL_NG
	'エラー
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1 + cint(agintError)
		if agintError = 7 then
			exit function
		else
			REDIM PRESERVE agstrHacchuDataTbl(0,0)
			agintError = SQL_SUCCESS
		end if
	case SQL_SUCCESS
		agintError = SQL_SUCCESS
	end select
	
	afGetHacchu = true
	
End function

sub CopyHTML()
'************************************************************************
'*  関数名　　: Sub CopyHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/26 Ver 001 版数を001とする by 宮城
'************************************************************************
%>
<BODY onload="afInnerHTML(0,0);afInnerHTML(0,1);
		      csChgSecondListValue(frmCopy.selMotoHaccyu,
									 frmCopy.selMotoIchiran.selectedIndex,false,false,false,
												valGyotaiHacchu,
												txtGyotaiHacchu,
												cntGyotaiHacchu);
			  csChgSecondListValue(frmCopy.selSakiHaccyu,
									 frmCopy.selSakiIchiran.selectedIndex,false,false,false,
												valGyotaiHacchu,
												txtGyotaiHacchu,
												cntGyotaiHacchu);">
<form action="copy.asp" method="POST" name="frmCopy" target="fraCopy" onsubmit="return false">
<!--複写登録ヘッダ-->
<table width="560px"  BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" nowrap>
		<font color="white">複写元条件</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="100px" nowrap>
			<input type="radio" value="0" name=rdomoto checked onclick="afInnerHTML(0,0);
									lbMotoNM.innerHTML = '業態名';
									 csChgSecondListValue(frmCopy.selMotoHaccyu,
									 frmCopy.selMotoIchiran.selectedIndex,false,false,false,
												valGyotaiHacchu,
												txtGyotaiHacchu,
												cntGyotaiHacchu);">業態
			<input type="radio" value="1" name=rdomoto onclick="afInnerHTML(1,0);
									lbMotoNM.innerHTML = '店舗名';
									 csChgSecondListValue(frmCopy.selMotoHaccyu,
									 frmCopy.selMotoIchiran.selectedIndex,false,false,false,
												valTenpoHacchu,
												txtTenpoHacchu,
												cntTenpoHacchu);
									">店舗
		</td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="45px" nowrap>
		<font color="white"><label id="lbMotoNM">店舗名</label></font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="200px" nowrap>
			<div id="idMotoMeisyo"></div>
		</td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="70px" nowrap>
		<font color="white">発注分類名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="200px" nowrap>
			<select name="selMotoHaccyu" style="WIDTH: 200px">
			</select>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="40px" nowrap rowspan="2">
		<input type="button" value="登録" id=button1 name=button1 style="width:40px" onclick="if(afChk()){frmCopy.submit();};">
		</td>
</tr>
<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" nowrap>
		<font color="white">複写先条件</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="100px" nowrap>
			<input type="radio" value="0" name=rdoSaki checked onclick="afInnerHTML(0,1);
									lbSakiNM.innerHTML = '業態名';
									 csChgSecondListValue(frmCopy.selSakiHaccyu,
									 frmCopy.selSakiIchiran.selectedIndex,false,false,false,
												valGyotaiHacchu,
												txtGyotaiHacchu,
												cntGyotaiHacchu);">業態
			<input type="radio" value="1" name=rdoSaki onclick="afInnerHTML(1,1);
									lbSakiNM.innerHTML = '店舗名';
									 csChgSecondListValue(frmCopy.selSakiHaccyu,
									 frmCopy.selSakiIchiran.selectedIndex,false,false,false,
												valTenpoHacchu,
												txtTenpoHacchu,
												cntTenpoHacchu);
									">店舗
		</td>		
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="45px" nowrap>
		<font color="white"><label id="lbSakiNM">店舗名</label></font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="200px" nowrap>
			<div id="idSakiMeisyo"></div>
		</td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="70px" nowrap>
		<font color="white">発注分類名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="200px" nowrap>
			<select name="selSakiHaccyu" style="WIDTH: 200px">
			</select>
		</td>
</tr>
</table>
<br>
	<input type="hidden" name="hidPhase" value ="2">
	<input type="hidden" name="selKigyoList" value ="<%=aglngKigyoCd%>">
</form>
<%call innerHTML()%>
</BODY>
</HTML>
<%end sub


sub innerHTML()
'************************************************************************
'*  関数名　　: function afInnerHTML() 
'*  版数　　　: 001
'*  機能概要　: innerHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/27 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(xFlg,xCopy)
{
	var apstrHTML = "";
	//xFlg=0 業態
	//xFlg=1 店舗
	//xCopy=0 複写元
	//xCopy=1 複写先
	if(xFlg==1){		
		if(xCopy==0){
			//複写元店舗名称セット
			apstrHTML = "<select name='selMotoIchiran' style='WIDTH:200px' "
			apstrHTML = apstrHTML + "onchange='csChgSecondListValue(frmCopy.selMotoHaccyu, "
			apstrHTML =	apstrHTML + "frmCopy.selMotoIchiran.selectedIndex,"
			apstrHTML =	apstrHTML + "false,false,false,valTenpoHacchu,txtTenpoHacchu,cntTenpoHacchu);'>"
			<%	for apintIdx = 0 to ubound(agstrTenpoDataTbl,2) %>
				apstrHTML = apstrHTML + "<option value=<% = agstrTenpoDataTbl(0,apintIdx) %>><%=agstrTenpoDataTbl(1,apintIdx)%></option>"
			<%	next %>
			apstrHTML = apstrHTML + "</select>"
			idMotoMeisyo.innerHTML = apstrHTML;
		}
		else{
			//複写先店舗名称セット
			apstrHTML = "<select name='selSakiIchiran' style='WIDTH:200px' "
			apstrHTML = apstrHTML + "onchange='csChgSecondListValue(frmCopy.selSakiHaccyu, "
			apstrHTML =	apstrHTML + "frmCopy.selSakiIchiran.selectedIndex,"
			apstrHTML =	apstrHTML + "false,false,false,valTenpoHacchu,txtTenpoHacchu,cntTenpoHacchu);'>"
			<%	for apintIdx = 0 to ubound(agstrTenpoDataTbl,2) %>
				apstrHTML = apstrHTML + "<option value=<% = agstrTenpoDataTbl(0,apintIdx) %>><%=agstrTenpoDataTbl(1,apintIdx)%></option>"
			<%	next %>
			apstrHTML = apstrHTML + "</select>"
			idSakiMeisyo.innerHTML = apstrHTML;
		}
	}
	else{
		if(xCopy==0){
			//複写元業態名称セット
			apstrHTML = "<select name='selMotoIchiran' style='WIDTH:200px' "
			apstrHTML = apstrHTML + "onchange='csChgSecondListValue(frmCopy.selMotoHaccyu, "
			apstrHTML =	apstrHTML + "frmCopy.selMotoIchiran.selectedIndex,"
			apstrHTML =	apstrHTML + "false,false,false,valGyotaiHacchu,txtGyotaiHacchu,cntGyotaiHacchu);'>"
			<%	for apintIdx = 0 to ubound(agstrGyotaiDataTbl,2) %>
				apstrHTML = apstrHTML + "<option value=<% = agstrGyotaiDataTbl(0,apintIdx) %>><%=agstrGyotaiDataTbl(1,apintIdx)%></option>"
			<%	next %>
			apstrHTML = apstrHTML + "</select>"
			idMotoMeisyo.innerHTML = apstrHTML;
		
			
			}
		else{
			//複写先業態名称セット
			apstrHTML = "<select name='selSakiIchiran' style='WIDTH:200px' "
			apstrHTML = apstrHTML + "onchange='csChgSecondListValue(frmCopy.selSakiHaccyu, "
			apstrHTML =	apstrHTML + "frmCopy.selSakiIchiran.selectedIndex,"
			apstrHTML =	apstrHTML + "false,false,false,valGyotaiHacchu,txtGyotaiHacchu,cntGyotaiHacchu);'>"
			<%	for apintIdx = 0 to ubound(agstrGyotaiDataTbl,2) %>
				apstrHTML = apstrHTML + "<option value=<% = agstrGyotaiDataTbl(0,apintIdx) %>><%=agstrGyotaiDataTbl(1,apintIdx)%></option>"
			<%	next %>
			apstrHTML = apstrHTML + "</select>"
			idSakiMeisyo.innerHTML = apstrHTML;
		
			}
		}
}

function afChk(){
	//★★★★複写登録前チェック★★★★
	
	//複写元チェック
	if (document.frmCopy.rdomoto.value=0){
		if (frmCopy.selMotoHaccyu.value==''){
				alert("複写元の業態発注分類データが存在しません");
				return false;}
	}
	else{
		if (frmCopy.selMotoHaccyu.value==''){
				alert("複写元の発注分類データが存在しません");
				return false;}
	}
	
	//複写先チェック
	if (document.frmCopy.rdoSaki.value=0){
		if (frmCopy.selSakiHaccyu.value==''){
					alert("複写先の業態発注分類データが存在しません");
					return false;}
	}
	else{
		if (frmCopy.selSakiHaccyu.value==''){
					alert("複写先の発注分類データが存在しません");
					return false;}
	}		
	if (document.frmCopy.rdoSaki[0].checked==document.frmCopy.rdomoto[0].checked){
		if (frmCopy.selMotoIchiran.value==frmCopy.selSakiIchiran.value && frmCopy.selSakiHaccyu.value==frmCopy.selMotoHaccyu.value){
			alert("同一発注分類には複写できません");
			return false;}
	}
	
	
	if (confirm("複写登録を実行しますが、よろしいですか？")==false){return false;}
	else{return true;}	
}
-->
</script>
<%
end sub
%>

<%
Sub asKakuninHTML()
'************************************************************************
'*  関数名　　: Sub asKakuninHTML() 
'*  版数　　　: 001
'*  機能概要　: 確認用HTML
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/11/27 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim xMoto()  
Dim xSaki()  
Dim xTemp
Dim xSql 
	
	agintCheckMoto = request("rdomoto")							'複写元 業態:0 店舗:1		
	agintCheckSaki = request("rdosaki")							'複写先 業態:0 店舗:1
	aglngHaccyuMoto = request("selMotoHaccyu")					'複写元発注CD
	aglngHaccyuSaki = request("selSakiHaccyu")					'複写先発注CD
	aglngCodeMoto = request("selMotoIchiran")					'複写元店舗CDor業態CD
	aglngCodeSaki	= request("selSakiIchiran")					'複写先店舗CDor業態CD
	aglngKigyoCd = request("selKigyoList")						'企業CD

	if agintCheckMoto="0" then
		xSql = "SELECT M_業態.業態名称,カウント,発注分類名称 FROM M_業態 "
		xSql = xSql & " LEFT JOIN (SELECT M_業態発注分類.企業CD,M_業態発注分類.業態CD,IsNull(COUNT(M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD),0) AS カウント,発注分類名称 FROM M_業態ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "            RIGHT JOIN M_業態発注分類 ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_業態発注分類.企業CD"
		xSql = xSql & "            AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD=M_業態発注分類.業態CD AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD=M_業態発注分類.発注分類CD"
		xSql = xSql & "            WHERE M_業態発注分類.企業CD=" & aglngKigyoCd & " AND M_業態発注分類.業態CD=" & aglngCodeMoto
		xSql = xSql & "             AND M_業態発注分類.発注分類CD=" & aglngHaccyuMoto & " GROUP BY M_業態発注分類.企業CD,M_業態発注分類.業態CD,発注分類名称) AS WK_カウント"
		xSql = xSql & " ON M_業態.企業CD=WK_カウント.企業CD AND M_業態.業態CD=WK_カウント.業態CD"
		xSql = xSql & " WHERE M_業態.企業CD=" & aglngKigyoCd & " AND M_業態.業態CD=" & aglngCodeMoto
	'HTML作成
	else
		xSql = "SELECT M_店舗.店舗名称,カウント,発注分類名称 FROM M_店舗 "
		xSql = xSql & " LEFT JOIN (SELECT M_発注分類.企業CD,M_発注分類.店舗CD,IsNull(COUNT(M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD),0) AS カウント,発注分類名称 FROM M_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "            RIGHT JOIN M_発注分類 ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_発注分類.企業CD"
		xSql = xSql & "            AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD=M_発注分類.店舗CD AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD=M_発注分類.発注分類CD"
		xSql = xSql & "            WHERE M_発注分類.企業CD=" & aglngKigyoCd & " AND M_発注分類.店舗CD=" & aglngCodeMoto
		xSql = xSql & "             AND M_発注分類.発注分類CD=" & aglngHaccyuMoto & " GROUP BY M_発注分類.企業CD,M_発注分類.店舗CD,発注分類名称) AS WK_カウント"
		xSql = xSql & " ON M_店舗.企業CD=WK_カウント.企業CD AND M_店舗.店舗CD=WK_カウント.店舗CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd & " AND M_店舗.店舗CD=" & aglngCodeMoto
	end if
	
	select case cfMkArraySearchData(xSql,xTemp,xMoto,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	case SQL_NG
		agintError=SQL_NG
		call asErrorHTML
		exit sub
	end select

	if agintCheckSaki="0" then
		xSql = "SELECT M_業態.業態名称,カウント,発注分類名称  FROM M_業態 "
		xSql = xSql & " LEFT JOIN (SELECT M_業態発注分類.企業CD,M_業態発注分類.業態CD,IsNull(COUNT(M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD),0) AS カウント,発注分類名称 FROM M_業態ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "            RIGHT JOIN M_業態発注分類 ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_業態発注分類.企業CD"
		xSql = xSql & "            AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD=M_業態発注分類.業態CD AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD=M_業態発注分類.発注分類CD"
		xSql = xSql & "            WHERE M_業態発注分類.企業CD=" & aglngKigyoCd & " AND M_業態発注分類.業態CD=" & aglngCodeSaki
		xSql = xSql & "             AND M_業態発注分類.発注分類CD=" & aglngHaccyuSaki 
		xSql = xSql & "            GROUP BY M_業態発注分類.企業CD,M_業態発注分類.業態CD,発注分類名称) AS WK_カウント"
		xSql = xSql & " ON M_業態.企業CD=WK_カウント.企業CD AND M_業態.業態CD=WK_カウント.業態CD"
		xSql = xSql & " WHERE M_業態.企業CD=" & aglngKigyoCd & " AND M_業態.業態CD=" & aglngCodeSaki
	'HTML作成
	else
		xSql = "SELECT M_店舗.店舗名称,カウント,発注分類名称 FROM M_店舗 "
		xSql = xSql & " LEFT JOIN (SELECT M_発注分類.企業CD,M_発注分類.店舗CD,IsNull(COUNT(M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD),0) AS カウント,発注分類名称 FROM M_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "            RIGHT JOIN M_発注分類 ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_発注分類.企業CD"
		xSql = xSql & "            AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD=M_発注分類.店舗CD AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD=M_発注分類.発注分類CD"
		xSql = xSql & "            WHERE M_発注分類.企業CD=" & aglngKigyoCd & " AND M_発注分類.店舗CD=" & aglngCodeSaki
		xSql = xSql & "             AND M_発注分類.発注分類CD=" & aglngHaccyuSaki & " GROUP BY M_発注分類.企業CD,M_発注分類.店舗CD,発注分類名称) AS WK_カウント"
		xSql = xSql & " ON M_店舗.企業CD=WK_カウント.企業CD AND M_店舗.店舗CD=WK_カウント.店舗CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd & " AND M_店舗.店舗CD=" & aglngCodeSaki
	end if
	
	select case cfMkArraySearchData(xSql,xTemp,xSaki,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	case SQL_NG
		agintError=SQL_NG
		call asErrorHTML
		exit sub
	end select
	
	%>
	
	<body>
	<form id=form1 name="frmUpd" action="copy.asp?hidPhase=1" method="POST" target="_self">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center">
		<input type="hidden" name="rdomoto" value ="<%=agintCheckMoto%>">
		<input type="hidden" name="rdosaki" value ="<%=agintCheckSaki%>">
		<input type="hidden" name="selMotoHaccyu" value ="<%=aglngHaccyuMoto%>">
		<input type="hidden" name="selSakiHaccyu" value ="<%=aglngHaccyuSaki%>">
		<input type="hidden" name="selMotoIchiran" value ="<%=aglngCodeMoto%>">
		<input type="hidden" name="selSakiIchiran" value ="<%=aglngCodeSaki%>">
		<input type="hidden" name="selKigyoList" value ="<%=aglngKigyoCd%>">
		<table border="1" cellspacing="1" cellpadding="1" align="center">
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap align="left" bgcolor="<%=MASTER_TABLE_TITLE%>" width="70px">
				<font color="white">名称</font></td>
			<td nowrap rowspan="2" bgcolor="<%=MASTER_TABLE_TITLE%>" width="50px">
				<font color="white">複写元</font></td>
			<td nowrap align="left" width="200px"><%=xMoto(0,0)%></td>
			<td nowrap rowspan="2" bgcolor="<%=MASTER_TABLE_TITLE%>" width="50px">
				<font color="white">複写先</font></td>
			<td nowrap align="left" width="200px"><%=xSaki(0,0)%></td>
			<td nowrap align="center" width="100px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">現行登録件数</font></td>
			<td nowrap align="center" width="100px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">複写後登録件数</font></td>
			<td nowrap rowspan="2" bgcolor="<%=MASTER_TABLE_FIELD%>" width="70px">
				<input type="submit" value="登録" id=button1 name=button1 style="width:65px"><br>
				<input type="button" value="キャンセル" id=button1 name=button1 style="width:65px" onclick="frmUpd.action='copy.asp?hidPhase=0';frmUpd.submit();">
			</td>		
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap align="left" bgcolor="<%=MASTER_TABLE_TITLE%>"><font color="white">発注分類</font></td>
			<td nowrap align="left"><%=xMoto(2,0)%></td>
			<td nowrap align="left"><%=xSaki(2,0)%></td>
			<td nowrap align="center"><%=xSaki(1,0)%></td>
			<td nowrap align="center"><%=xMoto(1,0)%></td>
			</tr></table>
	</td></tr></table></center>
	</form>
	</body>
	</html>
<%
end sub%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー＆終了時HTML文作成
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/11/27 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case agintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		case 9
			apstrMsg = "店舗・業態マスタに必要なデータが存在しませんでした"
		case 7
			apstrMsg = "業態発注分類・発注分類マスタに必要なデータが存在しませんでした"
		case 99
			apstrMsg = "複写登録が終了しました"
	end select
	'HTML作成
	
	%>
	
	<body>
	<form>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red" ><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</form>
	</body>
	</html>
<%
end sub%>