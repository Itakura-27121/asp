<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : copy2.asp
'*  機能概要    : オーダブックマスタの複写登録検索画面を作成
'*  備考        :
'*  更新履歴    : 2004/08/09 Ver 001 版数を001とする  by toho大森
'*              : 2009/11/20 Rev.9.11.20 閉店非表示対応 by 池松
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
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

'---- add-sta (Rev 9.11.20) by y.ikematsu ----
Dim agstrDateG_F						'対象期間月度FROM
'---- add-end (Rev 9.11.20) by y.ikematsu ----

call main()

'---- add-sta (Rev 9.11.20) by y.ikematsu ----
	'データベース接続解除
	Call cfCloseDatabase
'---- add-end (Rev 9.11.20) by y.ikematsu ----


sub main()
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/08/09 Ver 001 版数を001とする  by toho大森
'*            : 2009/11/20 Rev.9.11.20 閉店非表示対応 by 池松
'************************************************************************

'セッションチェック
	if not cfSessionChk then exit sub
	
'---- add-sta (Rev 9.11.20) by y.ikematsu ----
	'DB接続
	call cfConnectDatabase	
'---- add-end (Rev 9.11.20) by y.ikematsu ----

	'★★★★★★★★フェイズ０	複写初期画面★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
	select case request("hidphase") 
	case "0"
		aglngKigyoCd = request("selKigyoList")
		aglngTenpoCd = Session("wk_BrcCD")
		agstrTenpoNm = Session("wk_BrcName")
		agstrUserId  = Session("LogonID")
		agstrSessionID	= session.SessionID	
		
		
'---- add-sta (Rev 9.11.20) by y.ikematsu ----
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if
'---- add-end (Rev 9.11.20) by y.ikematsu ----
					
			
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
'*  更新履歴　: 2004/08/09 Ver 001 版数を001とする  by toho大森
'*            : 2009/11/20 Rev.9.11.20 閉店非表示対応 by 池松
'************************************************************************
	Dim apstrSql

	afGetTenpo= false
	
	'店舗マスタからデータ取得(企業側起動時)
'---- upd-sta (Rev 9.11.20) by y.ikematsu ----
	'agstrSql = "SELECT 店舗CD,店舗名称 " _
	'		 & "FROM M_店舗 " _
	'		 & "WHERE 企業CD = " & aglngKigyoCd & " " _
	'		 & "ORDER BY 店舗CD"
	agstrSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 " _
			 & "FROM M_店舗 " _
			 & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " _
			 & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' " _
			 & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " _
			 & " ELSE '9999/99/99' END)>='" & agstrDateG_F & "' " _
			 & "ORDER BY M_店舗.店舗CD"
'---- upd-end (Rev 9.11.20) by y.ikematsu ----
		
	'業態マスタからデータ取得(企業側起動時)		
	apstrSql = "SELECT 業態CD,業態名称 " _
			 & "FROM M_業態 " _
			 & "WHERE 企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY 業態CD"
	
	
	agblnResultFlg_M = cfMkArraySearchData(apstrSql,agintGyotaiDataCnt,agstrGyotaiDataTbl,False)
	select case agblnResultFlg_M
	case SQL_NG
	'エラー
		agintError = SQL_NG
	'---- add-sta (Rev 9.11.20) by y.ikematsu ----
		call csOutputLogTxt(err.number, "afGetTenpo(copy2.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gmf260")
	'---- add-end (Rev 9.11.20) by y.ikematsu ----
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 5
		REDIM PRESERVE agstrGyotaiDataTbl(0,0)
	case SQL_SUCCESS
		agintError = 0
	end select
		
	agblnResultFlg_M = cfMkArraySearchData(agstrSql,agintTenpoDataCnt,agstrTenpoDataTbl,False)
	select case agblnResultFlg_M
	case SQL_NG
	'エラー
		agintError = SQL_NG
	'---- add-sta (Rev 9.11.20) by y.ikematsu ----
		call csOutputLogTxt(err.number, "afGetTenpo(copy2.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gmf260")
	'---- add-end (Rev 9.11.20) by y.ikematsu ----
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
'*  更新履歴　: 2004/08/09 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrsql

	afGetHacchu = false
	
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
	
	agblnResultFlg_GH = cfMkArraySearchData(apstrsql,agintGyotaiHacchuDataCnt,agstrGyotaiHacchuDataTbl,False)
	select case agblnResultFlg_GH
	case SQL_NG
	'エラー
		agintError = SQL_NG
	'---- add-sta (Rev 9.11.20) by y.ikematsu ----
		call csOutputLogTxt(err.number, "afGetHacchu(copy2.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gmf260")
	'---- add-end (Rev 9.11.20) by y.ikematsu ----
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 6
		REDIM PRESERVE agstrGyotaiHacchuDataTbl(0,0)
	case SQL_SUCCESS
		agintError = 0
	end select
	
	agblnResultFlg_H = cfMkArraySearchData(agstrSql,agintHacchuDataCnt,agstrHacchuDataTbl,False)
	select case agblnResultFlg_H
	case SQL_NG
	'エラー
		agintError = SQL_NG
	'---- add-sta (Rev 9.11.20) by y.ikematsu ----
		call csOutputLogTxt(err.number, "afGetHacchu(copy2.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gmf260")
	'---- add-end (Rev 9.11.20) by y.ikematsu ----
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
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/08/09 Ver 001 版数を001とする  by toho大森
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<BODY onload="afInnerHTML(0,0);
		      csChgSecondListValue(frmCopy.selMotoHaccyu,
									 frmCopy.selMotoIchiran.selectedIndex,false,false,false,
												valGyotaiHacchu,
												txtGyotaiHacchu,
												cntGyotaiHacchu);">
<form action="copy3.asp?hidphase=0" method="POST" name="frmCopy" target="fraCopyMeisai" onsubmit="return false">
<!--複写登録ヘッダ-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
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
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" nowrap>
		<font color="white"><label id="lbMotoNM">業態名</label></font>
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
</tr>
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" nowrap>
		<font color="white">複写先条件</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="100px" nowrap>
		<input type="radio" value="0" name=rdoSaki checked>業態
		<input type="radio" value="1" name=rdoSaki>店舗
	</td>		
	<!--発注区分名称-->
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" nowrap>
		<font color="white"><label id="lbSakiNM">発注分類名称</label></font>
	</td>
	<td colspan=3 NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
		＊<INPUT type="text" name="txtHacchuKbnNM" style="HEIGHT: 18px; WIDTH: 220px;">＊
		&nbsp;&nbsp;&nbsp;
		<input type="button" value="検　索" id=button1 name=button1 style="width:70px" 
		 onclick="if(afChk()){button1.setAttribute("disabled", true);frmCopy.submit();};">
		&nbsp;&nbsp
		<input type="button" value="閉じる" id=reset1  name=reset1  style="width:70px" 
		 onclick="if (confirm('複写登録画面を終了します。よろしいですか？')==true){top.window.close();}">
	</td>
</tr>
</table>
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
'*  更新履歴　: 2004/08/09 Ver 001 版数を001とする  by toho大森
'*            : Rev 12.7.24 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'************************************************************************
	Dim apintIdx
%>
<script Language="JavaScript">
<!--
<%Call csFuncChkSQL%>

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
	if (document.frmCopy.rdomoto.value==0){
		if (frmCopy.selMotoHaccyu.value==''){
				alert("複写元の業態発注分類データが存在しません");
				return false;}
	}
	else{
		if (frmCopy.selMotoHaccyu.value==''){
				alert("複写元の発注分類データが存在しません");
				return false;}
	}
	//SQLﾁｪｯｸ(不正文字が入力されてないか)
	if (csFuncChkSQL(document.frmCopy.txtHacchuKbnNM)==false){return false};
	
return true;
}
-->
</script>
<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー＆終了時HTML文作成
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/08/09 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case agintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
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


<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: true or false
'*  備考　　　:
'*  更新履歴　: 2009/11/20 Rev.9.11.20 新規作成 by 池松
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xintGetudoFlg
	Dim xstrKessanM
	Dim xstrKessanD
	Dim xstrGetudo
	Dim xstrSysDate
	Dim xstrDateG_T
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetHiduke(copy2.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gmf260")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	'月度ﾌﾗｸﾞ
	xintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	xstrKessanM = right("00" & clng(apstrData(0,0)),2)
	xstrKessanD = right("00" & clng(apstrData(1,0)),2)
	
	'月度を検索
	call csGetGetudo(format(xstrSysDate,"yyyy/mm/dd"),xstrKessanD,xintGetudoFlg,xstrGetudo)
	call csGetGetudoDate(xstrGetudo,xstrKessanD,xintGetudoFlg,agstrDateG_F,xstrDateG_T)

	afGetHiduke = true

End function
%>