<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考	  	  : SVR機能
'*  更新履歴　　　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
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

var popHelp;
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
	if (popHelp==null){
		return true;
	}
	if (popHelp.closed){
		return true;
	}else{
		popHelp.close();
	}

}	

function ajPop()
{
var url
var option

	asWindowChk();
	
	url = '../gmr270/pop.asp?'

	option = 'width=600,height=400,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	popHelp = window.open(url,'Help',option)
}
//発注分類のリストボックスをクリア
function asSelClear()
{
	frmKensaku.selHacchu[0].selected = true;
	for(var i = 1;i<= frmKensaku.selHacchu.length-1;i++){
		frmKensaku.selHacchu[i].selected = false;
	}		
}

// 入力リセットボタン押下処理
function afReset()
{
	frmKensaku.reset();
	asSetKensu();
}

//-->

</script>
</head>

<%
	call csGetCookie
	call csSetCookie

	'■ 定数宣言
	Const P_CON_MAX_TENPO_NUM = 200

Dim aglngSvrKigyoCd						'SVR企業CD(ﾛｸﾞｵﾝ企業)
Dim agstrSvrUserId						'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)

Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrTenpoNm						'所属店舗名
Dim agstrUserId							'ﾕｰｻﾞｰID

Dim agstrHacchuTbl()					'発注分類保存配列
Dim agintHacchuCnt						'発注分類保存配列・件数
Dim agstrTenpoTbl()						'店舗保存配列
Dim agintTenpoCnt						'店舗保存配列・件数
Dim agstrTitleTbl()						'ﾀｲﾄﾙ保存配列
Dim agintTitleCnt						'ﾀｲﾄﾙ保存配列・件数
Dim agintError							'エラー処理コード
Dim apintI								'カウンタ
Dim agstrSql
Dim agintTenpoKbn						'店舗区分
Dim agblnResultFlg						'発注分類検索結果フラグ
Dim agintComType						'利用者区分
Dim agstrGyotaiHacchuTbl()				'業態発注分類保存配列
Dim agintGyotaiHacchuCnt				'業態発注分類保存配列・件数
Dim agstrGyotaiTbl()					'業態保存配列
Dim agintGyotaiCnt						'業態保存配列・件数
Dim agstrKigyoTbl()						'企業保存配列
Dim agintKigyoCnt						'企業保存配列・件数

Dim agstrGyotaiFlg
Dim agstrTenpoFlg
Dim agstrHaccyuFlg
Dim agstrGHaccyuFlg
Dim agstrTitleFlg
Dim xUpIdx

Dim agstrAllKigyoCd						'全抽出企業データ
Dim agstrAllTenpoCd						'全抽出店舗データ
Dim agstrAllKigyoTenpoCd				'全抽出店舗データ
Dim agstrAllGyotaiCd					'全抽出業態データ
Dim agstrAllKigyoGyotaiCd				'全抽出業態データ

Dim agstrDateG_F					   '決算月

Dim astrReqSelKigyoTenpoCSV			   '企業+店舗CSV(閉店店舗対応)

	call asMain()
	call csOpenTenpoSubWin()
	'データベース接続解除
	call cfCloseDatabase
	'店舗検索呼出
	Call csOpenTenpoSubWin_select


%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
Dim apintHaccyuFlg

	'セッションチェック
	if not cfSessionChk then exit sub
	'DB接続
	call cfConnectDatabase

	'ログイン情報から企業CDを変数に格納
	aglngSvrKigyoCd = Session("wk_ComCD")
	agstrSvrUserId = Session("LogonId")

	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	agstrTenpoNm = Session("wk_BrcName")

	agintComType = cstr(Session("wk_ComType")) '利用者区分
	
	'決算月度取得
	if Not (afGetHiduke()) then
		call asErrorHTML
		exit sub
	end if

	'店舗CSVを取得(閉店店舗対応)
	if Not (afGetTenpoCSV()) then
		call asErrorHTML
		exit sub
	end if

	'仕入先取得
	if not(afGetKigyoCd()) then
		call asErrorHTML
		exit sub
	end if
	
	'店舗マスタより店舗区分取得
'	if Not (afGetTenpoKbn()) then
'		call asErrorHTML
'		exit sub
'	end if
	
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
	'検索条件のﾀｲﾄﾙ取得
	if Not (afGetTitle()) then
		call asErrorHTML
		exit sub
	end if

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

	xUpIdx=2
	
	'JAVA文作成
	call asEditJAVA
	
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
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
Dim xOnload
	
%>

<!--HTML本文開始-->
<body onUnload="asWindowChk();" onload="afInnerHTML();asSetKensu();<%=xOnload%>">

	<!--検索条件ヘッダ-->
	<table  height="100%" width="100%" align=center>
	<tr><td>
	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	

	<!--検索条件-->
	<table WIDTH="440px" BORDER="1" CELLSPACING="1" CELLPADDING="0"  bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
	<!--表示件数-->
	<tr height="23px">
		<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font></td>
		<td NOWRAP WIDTH="270px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKensu" style="WIDTH:45px">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>
			件</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
			<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" onclick="afInnerHTML();afReset();">
		</td></tr>
		
	<!--検索条件-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">検索条件</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<input type="radio" value="1" name="rdoJyoken" onclick="afChangeJyoken(<%=xUpIdx+1%>);afChangeGyotai();" checked>業態
			<input type="radio" value="2" name="rdoJyoken" onclick="afChangeJyoken(<%=xUpIdx+2%>);">店舗</td></tr>
	<!--店舗名-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white" id="idTenpoNm">業態名</font>	</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			<select name="selTenpoList" style="WIDTH:100%" onchange="afChangeTenpo();" onfocus="afFocusTenpo();">
			<%call csMakeList(agstrGyotaiTbl,0,1,null,false,agintGyotaiCnt)%>
			</select></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center" id="idSearchTenpo"></td></tr>

	<!--発注分類-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">発注分類</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<select name="selHacchu" style="WIDTH: 268px" size=1>
				<OPTION selected value=0>選択なし</OPTION>
			<%call csMakeList(agstrGyotaiHacchuTbl,1,2,null,false,agintGyotaiHacchuCnt)%>
			</select>
		</td></tr>
	
	<%'コード出力区分 → 追加 %>
	<!--コード出力-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">ｺｰﾄﾞ出力</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<input type="radio" name="rdoCodePrn" onclick="frmKensaku.hidCodePrn.value=1;" checked>なし
			<input type="radio" name="rdoCodePrn" onclick="frmKensaku.hidCodePrn.value=2;">業者食材
			<input type="radio" name="rdoCodePrn" onclick="frmKensaku.hidCodePrn.value=3;">企業食材</td></tr>
	<!--コード出力-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">ﾌｫｰﾏｯﾄ</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan="2">
			<input type="radio" name="rdoSize" checked value="A4" onclick="frmKensaku.hidSize.value=1">A4縦
			<input type="radio" name="rdoSize" value="B4" onclick="frmKensaku.hidSize.value=2">B4横</td></tr>
	<!--ﾀｲﾄﾙ出力-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">ﾀｲﾄﾙ出力</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan="2">
			<select name="selTitleList" style="WIDTH:268px" >
			<option value="0" selected>標準ﾀｲﾄﾙ</option>
				<%call csMakeList(agstrTitleTbl,0,1,null,false,agintTitleCnt)%>
			</select></td></tr></table>	

		<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
		<INPUT type="hidden" name="hidGyotaiCd" value=<% = agstrAllGyotaiCd %>>
		<INPUT type="hidden" name="hidTenpoCd" value=<% = agstrAllTenpoCd %>>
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
		<%'コード出力区分(検索用・プレビュー用) → 追加 %>
		<INPUT type="hidden" name="hidCodePrn" value="1">
		<INPUT type="hidden" name="hidCodePrn2">
		<INPUT type="hidden" name="hidSize">	
		<INPUT type="hidden" name="hidPhase" value=<% = Request("hidPhase") %>>
		<INPUT type="hidden" name="hidKigyoTenpoCd" value=<% = agstrAllKigyoTenpoCd %>>
		<INPUT type="hidden" name="hidKigyoGyotaiCd" value=<% = agstrAllKigyoGyotaiCd %>>
		<INPUT type="hidden" name="hidAllKigyoCd" value=<% = agstrAllKigyoCd %>>
		<table width="440px" align="center"><tr height="20px"><td width="430px" align="right">
		<a href="javascript:ajPop();"><font color="red">注意事項･項目説明はここをクリック</font></a>
		</td></tr></table>
	</form>
	</td></tr></table>	
</body>
</html>
<%
End Sub
%>

<%
function afGetTenpoCSV()
'************************************************************************
'*  関数名　　: function afGetTenpoCSV() 
'*  版数　　　: 001
'*  機能概要　: 店舗CSVを取得(閉店店舗対応)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
	afGetTenpoCSV= false
	
	'閉店店舗を含まない店舗データを取得
	If Not cfGetTenpoCSV(aglngSvrKigyoCd, agstrSvrUserId, 99, Right(Session("PROCID"),1), astrReqSelKigyoTenpoCSV, True, false, agstrDateG_F, false) Then
		Call csOutputLogTxt(err.number, "afGetTenpoCSV(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gmr273")
		agintError = 99
		Exit Function
	End If
		
	afGetTenpoCSV= true
	
End function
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
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngSvrKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmr273")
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
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
	Dim xIdx

	afGetTenpo = False
	
	'決算月度取得
'	if (afGetHiduke=false) then
'		call asErrorHTML
'		exit function
'	end if

	'店舗配列取得
	Select Case cfGetTenpoSVR(aglngSvrKigyoCd, agstrSvrUserId, agstrDateG_F, "", agintTenpoCnt, agstrTenpoTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error","gmr273")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 1
			Exit Function
	End Select
	
	'全抽出企業CD+店舗CD格納
	agstrAllKigyoCd = ""
	agstrAllTenpoCd = ""
	agstrAllKigyoTenpoCd = ""
	
	For xIdx = 0 To agintTenpoCnt-1
'		If CStr(agstrTenpoTbl(0,xIdx)) <> "0" Then
		If Trim(CStr(agstrTenpoTbl(0,xIdx))) > 0 Then
			If agstrAllKigyoCd <> "" Then
				agstrAllKigyoCd = agstrAllKigyoCd & ","
				agstrAllTenpoCd = agstrAllTenpoCd & ","
				agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & ","
			End If
			agstrAllKigyoCd = agstrAllKigyoCd & Left(CStr(agstrTenpoTbl(0,xIdx)),8)
			agstrAllTenpoCd = agstrAllTenpoCd & Right("000" & CStr(agstrTenpoTbl(0,xIdx)),4)
			agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & CStr(agstrTenpoTbl(0,xIdx))
		End If
	Next

	'正常終了
	afGetTenpo = True

End Function
%>

<%
function afGetTitle()
'************************************************************************
'*  関数名　　: function afGetTitle() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のﾀｲﾄﾙﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
Dim xSql

	afGetTitle= false
	
	'M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙからデータ取得
	xSql = "SELECT DISTINCT ﾀｲﾄﾙCD,ﾀｲﾄﾙ略称 FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ " 
	xSql = xSql & " INNER JOIN"
	xSql = xSql & " M_店舗"
	xSql = xSql & " ON M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ.企業CD = M_店舗.企業CD"
	xSql = xSql & " WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
	xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & astrReqSelKigyoTenpoCSV & ")"
	xSql = xSql & " ORDER BY ﾀｲﾄﾙCD"
		
	agstrTitleFlg=cfMkArraySearchData(xSql,agintTitleCnt,agstrTitleTbl,false)
	select case agstrTitleFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetTitle(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr273")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		afGetTitle= true
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTitle= true
	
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
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************

	Dim xIdx

	afGetGyotai= false
	
'	agstrSql = "SELECT 0,'選択なし' " _
'			 & "FROM M_企業 " _
'			 & "WHERE M_企業.企業CD = " & aglngSvrKigyoCd & " " _
'	         & "UNION SELECT M_業態.業態CD,M_業態.業態名称 " _
'			 & "FROM M_業態 " _
'			 & "WHERE M_業態.企業CD = " & aglngSvrKigyoCd & " " _
'			 & "ORDER BY 1 "

	'業態マスタからデータ取得
	agstrSql = "SELECT DISTINCT Right('0000000' + Convert(Varchar, M_業態.企業CD) ,8)" _
			 & "  + Right('000' + Convert(Varchar, M_業態.業態CD), 4)" _
			 & " ,M_業態.業態名称,M_業態.企業CD " _
			 & "FROM M_業態 " _
		  	 & "INNER JOIN " _
			 & "  M_店舗 " _
			 & "  ON M_業態.企業CD = M_店舗.企業CD" _
			 & "  AND M_業態.業態CD = M_店舗.業態CD " _
		  	 & "INNER JOIN " _
			 & "  M_SVR担当店舗 " _
			 & "  ON M_店舗.企業CD = M_SVR担当店舗.企業CD" _
			 & "  AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD" _
			 & " WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)" _
			 & "  + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & astrReqSelKigyoTenpoCSV & ")" _
			 & "ORDER BY 1 "
	
	agstrGyotaiFlg = cfMkArraySearchData(agstrSql,agintGyotaiCnt,agstrGyotaiTbl,false)
	select case agstrGyotaiFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetGyotai(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmr273")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 5
		exit function

	end select

	'全抽出企業CD+業態CD格納
	agstrAllGyotaiCd = ""
	agstrAllKigyoGyotaiCd = ""

	For xIdx = 0 To agintGyotaiCnt-1
		If Trim(CStr(agstrGyotaiTbl(0,xIdx))) > 0 Then
			If agstrAllGyotaiCd <> "" Then
				agstrAllGyotaiCd = agstrAllGyotaiCd & ","
				agstrAllKigyoGyotaiCd = agstrAllKigyoGyotaiCd & ","
			End If
			agstrAllGyotaiCd = agstrAllGyotaiCd & Right("000" & CStr(agstrGyotaiTbl(0,xIdx)),4)
			agstrAllKigyoGyotaiCd = agstrAllKigyoGyotaiCd & CStr(agstrGyotaiTbl(0,xIdx))
		End If
	Next

	afGetGyotai= true
	
End function
%>

<%
function afGetHacchu()
'************************************************************************
'*  関数名　　: function afGetHacchu() 
'*  版数　　　: 002
'*  機能概要　: 検索条件の発注データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************

	afGetHacchu = false
	
'	agstrSql = "SELECT DISTINCT 0,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
'			 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
'			 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
'			 & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " _
'		     & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " _
'			 & "WHERE M_発注分類.企業CD = " & aglngSvrKigyoCd & " " _
'			 & "AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "  _
'		     & "THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " _
'		     & "ELSE '9999/99/99' END)>='" & agstrDateG_F & "' " _
'			 & "UNION SELECT DISTINCT M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
'			 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
'			 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
'			 & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " _
'		     & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " _
'			 & "WHERE M_発注分類.企業CD = " & aglngSvrKigyoCd & " " _
'			 & "AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "  _
'		     & "THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " _
'		     & "ELSE '9999/99/99' END)>='" & agstrDateG_F & "' " _
'			 & " ORDER BY 1,2 "

	'配送部門マスタからデータ取得
	agstrSql = "SELECT DISTINCT 0,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
			 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
			 & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " _
		     & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " _
			 & "WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8) " _
			 & "                      + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & astrReqSelKigyoTenpoCSV & ") " _
			 & " GROUP BY right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 " _
			 & "UNION SELECT DISTINCT Convert(Numeric,  Right('0000000' + Convert(Varchar, M_企業.企業CD) ,8)" _
			 & "  + Right('000' + Convert(Varchar, M_発注分類.店舗CD), 4) )" _
			 & " ,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
			 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
			 & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " _
		     & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " _
			 & "WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8) " _
			 & "                      + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & astrReqSelKigyoTenpoCSV & ") " _
			 & " ORDER BY 1,2 "
	
	agstrHaccyuFlg = cfMkArraySearchData(agstrSql,agintHacchuCnt,agstrHacchuTbl,false)
	select case agstrHaccyuFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetHacchu(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmr273")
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
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************

	afGetGyotaiHacchu = false
	
'	agstrSql = "SELECT DISTINCT 0,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_業態発注分類 " _
'			 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
'			 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
'			 & "WHERE M_業態発注分類.企業CD = " & aglngSvrKigyoCd & " GROUP BY 発注分類CD,発注分類名称 " _
'	         & "UNION SELECT DISTINCT M_業態発注分類.業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_業態発注分類 " _
'			 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
'			 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
'			 & "WHERE M_業態発注分類.企業CD = " & aglngSvrKigyoCd & " ORDER BY 1,2 "
'			 & "ORDER BY 1,2 "
	'配送部門マスタからデータ取得
	agstrSql = "SELECT DISTINCT 0,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_業態発注分類 " _
			 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
			 & "WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_業態発注分類.企業CD) ,8) " _
			 & "  + Right('000' + Convert(Varchar, M_業態発注分類.業態CD), 4) ) IN (" & agstrAllKigyoGyotaiCd & ") " _
			 & "GROUP BY 発注分類CD,発注分類名称 " _
	         & "UNION SELECT DISTINCT Convert(Numeric,  Right('0000000' + Convert(Varchar, M_企業.企業CD) ,8)" _
			 & "  + Right('000' + Convert(Varchar, M_業態発注分類.業態CD), 4) )" _
			 & " ,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_業態発注分類 " _
			 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
			 & "WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_業態発注分類.企業CD) ,8) " _
			 & "  + Right('000' + Convert(Varchar, M_業態発注分類.業態CD), 4) ) IN (" & agstrAllKigyoGyotaiCd & ") " _
			 & "ORDER BY 1,2 "

	agstrGHaccyuFlg = cfMkArraySearchData(agstrSql,agintGyotaiHacchuCnt,agstrGyotaiHacchuTbl,false)
	select case agstrGHaccyuFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetGyotaiHacchu(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmr273")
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
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************

	afGetKigyoCd = false
	
	agstrSql = "SELECT " & aglngSvrKigyoCd & ",M_企業.企業略称 " _
				 & "FROM M_企業 " _
				 & "WHERE M_企業.企業CD = " & aglngSvrKigyoCd
				 
	agblnResultFlg = cfMkArraySearchData(agstrSql,agintKigyoCnt,agstrKigyoTbl,false)
	select case agblnResultFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetKigyoCd(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmr273")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 4
		exit function
	case SQL_SUCCESS

	end select
	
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
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gmr270/error.asp?errorCd=<% = agintError %>&apsql=<%=agstrSql%>";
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
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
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
//var xTenpoKbn = <%=agintTenpoKbn%>;				//店舗区分
var xGyotaiCnt = <%=agintGyotaiCnt%>;			//業態件数
var xTenpoCnt = <%=agintTenpoCnt%>;				//店舗件数
var xaryGyotaiData = new Array(xGyotaiCnt);		//業態テーブル
var xaryTenpoData = new Array(xTenpoCnt);		//店舗テーブル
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
	afChangeJyoken(3);
}

function afSetselHacchu(){
	var apintCnt;
	var apstrHacchuCd;

	if (frmKensaku.selTenpoList.value==0 && frmKensaku.selHacchu.value=="NOSELECT"){
		if (confirm("発注分類および店舗(業態)が選択されていませんがよろしいですか")==false){
			return;}
	}

	if (frmKensaku.selTitleList.value==""){
		alert("ﾀｲﾄﾙ出力を選択してください");
		return;
	}
	
	frmKensaku.hidTenpoList.value = frmKensaku.selTenpoList.value;
//	if (xTenpoKbn == "1"){
//		frmKensaku.hidTenpoNm.value=frmKensaku.selTenpoList[frmKensaku.selTenpoList.selectedIndex].text;
//	}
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
/*	case 1:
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
		xKigyoCd = <%=aglngKigyoCd%>
		if (xTenpoKbn == "1"){
			sStr = "<INPUT type='button' value='店舗検索' name=btnSearchTenpo style='HEIGHT: 21px; WIDTH: 90px' onclick=csOpenTenpoOnlySubWinS('frmKensaku.selTenpoList',xKigyoCd,'<%=agstrDateG_F%>','undefined','')>"

			idSearchTenpo.innerHTML = sStr;
		}else{
			idSearchTenpo.innerHTML="　";
		}
		afChangeTenpo();
		break;
*/	case 3:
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
		xKigyoCd = <%=aglngSvrKigyoCd%>
//		if (xTenpoKbn == "1"){
//			sStr = "<INPUT type='button' value='店舗検索' name=btnSearchTenpo style='HEIGHT: 21px; WIDTH: 90px' onclick=csOpenTenpoOnlySubWinS('frmKensaku.selTenpoList',xKigyoCd,'<%=agstrDateG_F%>','undefined','')>"
			sStr = "<INPUT type='button' value='店舗検索' name=btnSearchTenpo style='HEIGHT: 21px; WIDTH: 90px' onclick=csOpenTenpoSubWin_select('frmKensaku.selTenpoList',xKigyoCd,'<%=agstrDateG_F%>','',<%=Right(Session("PROCID"),1)%>,'',undefined,12)>"

			idSearchTenpo.innerHTML = sStr;
//		}else{
//			idSearchTenpo.innerHTML="　";
//		}
		idTenpoNm.innerHTML="店舗";
		afChangeTenpo();
		break;
/*	case 5:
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
*/		break;
	}
}
//検索条件"業態"に変更時
function afChangeGyotai(){
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//店舗・業態変更
function afChangeTenpo()
{
	if (frmKensaku.hidJyokenKbn.value == "1"){
		csChgSecondListValue(frmKensaku.selHacchu,frmKensaku.selTenpoList.selectedIndex,null,false,true,valGyotaiHacchu,txtGyotaiHacchu,cntGyotaiHacchu);
	}else{
		csChgSecondListValue(frmKensaku.selHacchu,frmKensaku.selTenpoList.selectedIndex,null,false,true,valHacchu,txtHacchu,cntHacchu);
	}
					
}

//店舗・業態にフォーカス移動
function afFocusTenpo()
{
	afChangeTenpo();
}

//表示件数セット
function asSetDispCnt()
{
	csSetCookie("DefaultKensu",frmKensaku.selKensu.value);
	csSetCookie("DefaultType",frmKensaku.hidJyokenKbn.value);
	csSetCookie("DefaultOut",frmKensaku.hidCodePrn.value);
	csSetCookie("DefaultSize",frmKensaku.hidSize.value);
	csSetCookie("DefaultTitle",frmKensaku.selTitleList.value);
}

//デフォルト設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.selKensu.value=jchkNo;	
	jchkNo = csGetCookie("DefaultType");
	if (jchkNo==""){jchkNo=1}
	frmKensaku.rdoJyoken[jchkNo-1].checked=true;	
	if (jchkNo==2){
		afChangeJyoken(<%=xUpIdx+2%>)}
	else{
		afChangeJyoken(<%=xUpIdx+1%>)}
		
	frmKensaku.hidJyokenKbn.value=jchkNo;
	jchkNo = csGetCookie("DefaultOut");
	if (jchkNo==""){jchkNo=1}
	frmKensaku.rdoCodePrn[jchkNo-1].checked=true;	
	frmKensaku.hidCodePrn.value=jchkNo;
	jchkNo = csGetCookie("DefaultSize");
	if (jchkNo==""){jchkNo=1}
	frmKensaku.rdoSize[jchkNo-1].checked=true;	
	frmKensaku.hidSize.value=jchkNo;
	jchkNo = csGetCookie("DefaultTitle");
	if (jchkNo==""){jchkNo=0}
	frmKensaku.selTitleList.value=jchkNo;	
	
	//検索条件"業態"が選択されている場合、
	//店舗検索ウィンドウが開いていれば閉じる
	if (frmKensaku.rdoJyoken.value=1){
		afChangeGyotai();
	}
	
}
//-->
</script>
<%
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: true or false
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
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
	Dim xstrDateG_F
	
	Dim xlngKigyoCd
	
	'企業起動の場合 -- ログイン企業CD
	xlngKigyoCd = aglngSvrKigyoCd
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & xlngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gmr273")
		agintError = 99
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
	call csGetGetudoDate(xstrGetudo,xstrKessanD,xintGetudoFlg,xstrDateG_F,xstrDateG_T)

	agstrDateG_F = xstrDateG_F
	afGetHiduke = true 

End function
%>