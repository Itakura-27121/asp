<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : search.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　    : 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*  更新履歴	  : 2009/06/26 Rev 9.6.26 複数店舗検索機能、閉店店舗非表示機能追加 by 大庭
'*				  : Rev 12.12.13 閉店店舗が表示されるﾊﾞｸﾞ修正 by 高木
'*				  : Rev 15.6.1   PF売上実績DLの原価表示対応 by 八太 
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//企業セレクトボックス onchange
function afChangSelKigyo(){
	csChgSecondListValue(frmSearch.selTiku,frmSearch.selKigyo.selectedIndex,null,true,true,valTiku,txtTiku,cntTiku)
	csChgSecondListValue(frmSearch.selGyotai,frmSearch.selKigyo.selectedIndex,null,true,true,valGyotai,txtGyotai,cntGyotai)
	csChgSecondListValue(frmSearch.selTenpo,frmSearch.selKigyo.selectedIndex,null,true,true,valTenpo,txtTenpo,cntTenpo)
	afjWinClose();
	if (frmSearch.selKigyo.value=='NOSELECT'){
		frmSearch.btnSearchTenpo.disabled=true
	}else{
		frmSearch.btnSearchTenpo.disabled=false
	}
}
//リセットボタン押下
function afReset(){
	frmSearch.selKigyo.selectedIndex='NOSELECT'
	csChgSecondListValue(frmSearch.selTiku,0,null,true,true,valTiku,txtTiku,cntTiku)
	csChgSecondListValue(frmSearch.selGyotai,0,null,true,true,valGyotai,txtGyotai,cntGyotai)
	csChgSecondListValue(frmSearch.selTenpo,0,null,true,true,valTenpo,txtTenpo,cntTenpo)
	afInnerHTML(frmSearch.hidKikanFlg.value);
	
	afjWinClose();
}
//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}	
//-->
</script>

</head>

<%

'変数宣言
Dim aglngKigyoCd				'ﾛｸﾞｲﾝ企業コード
Dim agKigyoTotal				'企業ﾃﾞｰﾀ総数
Dim agKigyoTblData()			'企業ﾃﾞｰﾀ配列
Dim agstrKigyoResult			'企業ﾃﾞｰﾀ結果
Dim agGyotaiTotal				'業態ﾃﾞｰﾀ総数
Dim agGyotaiTblData()			'業態ﾃﾞｰﾀ配列
Dim agstrGyotaiResult			'業態ﾃﾞｰﾀ結果
Dim agTikuTotal					'地区ﾃﾞｰﾀ総数
Dim agTikuTblData()				'地区ﾃﾞｰﾀ配列
Dim agstrTikuResult				'地区ﾃﾞｰﾀ結果
Dim agTenpoTotal				'店舗ﾃﾞｰﾀ総数
Dim agTenpoTblData()			'店舗ﾃﾞｰﾀ配列
Dim agstrTenpoResult			'店舗ﾃﾞｰﾀ結果
Dim agstrPrcID                  'プロシージャID（GIR270;通常 or GIR273;SVR）
Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim xstrYear					'年度
Dim xstrMonth					'月度
Dim xstrStartDate				'月度開始日
Dim xstrEndDate					'月度終了日


	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*			　: Rev 12.12.13 閉店店舗が表示されるﾊﾞｸﾞ修正 by 高木
'************************************************************************

	
	'ログイン情報から変数に格納
	aglngKigyoCd   = Session("wk_ComCD")
	agstrPrcID	   = Session("PROCID")
	
	
	'システム日付取得
	agstrSysDate=cfSetDatetime

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML
		exit sub
	end if
			
	'日付データ取得
	if not (afGetGatudo()) then
		exit sub
	end if
				
	'企業ﾃﾞｰﾀ取得
	if not (afGetKigyo()) then
		exit sub
	end if
			
	'業態ﾃﾞｰﾀ取得
	if not (afGetGyotai()) then
		exit sub
	end if
			
	'地区ﾃﾞｰﾀ取得
	if not (afGetTiku()) then
		exit sub
	end if
			
	'店舗ﾃﾞｰﾀ取得
	if not (afGetTenpo()) then
		exit sub
	end if

	'対象日付部HTML作成
	call asTaisyoKikanSet

	'HTML作成
	call asEditHTML

			

	
End Sub
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　	: afGetKigyo() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: FCｻﾞｰ企業を検索
'*  更新履歴　  : 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim xStr 
Dim xIdx
	
	afGetKigyo = false	'戻値初期化
	
	'SQL文作成
	xStr = "SELECT M_企業.企業CD,'(自企業)', 0,M_企業.企業略称 FROM M_企業" 
	xStr = xStr & " WHERE M_企業.企業CD = " & aglngKigyoCd
	xStr = xStr & " UNION "
	xStr = xStr & " SELECT M_企業.企業CD, M_企業.企業略称, M_企業.企業CD, M_企業.企業略称 FROM M_企業"
	xStr = xStr & " INNER JOIN "
	xStr = xStr & " (SELECT M_店舗.企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
	xStr = xStr & " ON M_企業.企業CD=FC_店舗.企業CD "
	xStr = xStr & " GROUP BY M_企業.企業CD,M_企業.企業略称 "
	xStr = xStr & " ORDER BY 3" 

	'検索データの取得
	agstrKigyoResult = cfMkArraySearchData(xStr,agKigyoTotal,agKigyoTblData,false)
	Select Case agstrKigyoResult
		case SQL_NG
			'Dbエラー時処理
			call csOutputLogTxt(err.number, "afGetKigyo(search.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			agintError = 99
			call asErrorHTML
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 2
			call asErrorHTML
			exit function
	end select

	afGetKigyo = true	'戻値セット

end function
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
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim xStr	'SQL文
Dim xIdx

	afGetGyotai=false
	
	xStr = "select M_店舗.企業CD,M_店舗.業態CD,業態名称,0 "
	xStr = xStr & " from M_店舗 "
	xStr = xStr & " left join M_業態 "
	xStr = xStr & " on M_店舗.企業CD=M_業態.企業CD "
	xStr = xStr & " and M_店舗.業態CD=M_業態.業態CD "
	xStr = xStr & " where M_店舗.企業CD=" & aglngKigyoCd
	xStr = xStr & " union "
	xStr = xStr & " select M_店舗.企業CD,M_店舗.業態CD,業態名称,M_店舗.企業CD "
	xStr = xStr & " from M_店舗 "
	xStr = xStr & " left join M_業態 "
	xStr = xStr & " on M_店舗.企業CD=M_業態.企業CD "
	xStr = xStr & " and M_店舗.業態CD=M_業態.業態CD "
	xStr = xStr & " where FCｻﾞｰ企業CD=" & aglngKigyoCd
	
	xStr = xStr & " order by 4,2 "
	
	agstrGyotaiResult = cfMkArraySearchData(xStr,agGyotaiTotal,agGyotaiTblData,false)
	select case agstrGyotaiResult
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afGetGyotai(search.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			agintError = 99
			call asErrorHTML
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 3
			call asErrorHTML
			exit function
		case SQL_SUCCESS
	end select
	
	afGetGyotai=true

end function
%>
<%
function afGetTiku()
'************************************************************************
'*  関数名　　: function afGetTiku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の地区データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim xStr	'SQL文
Dim xIdx

	afGetTiku=false

	xStr = "select 企業CD,地区CD,地区名称,0 from M_地区 where 企業CD=" & aglngKigyoCd
	xStr = xStr & " union "
	xStr = xStr & " select M_店舗.企業CD,M_店舗.地区CD,地区名称,M_店舗.企業CD from M_地区 "
	xStr = xStr & " left join M_店舗 "
	xStr = xStr & " on M_地区.企業CD = M_店舗.企業CD "
	xStr = xStr & " and M_地区.地区CD = M_店舗.地区CD "
	xStr = xStr & " where FCｻﾞｰ企業CD=" & aglngKigyoCd
	xStr = xStr & " order by 4,2 "
	
	agstrTikuResult = cfMkArraySearchData(xStr,agTikuTotal,agTikuTblData,false)
	select case agstrTikuResult
	case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afGetTiku(search.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			agintError = 99
			call asErrorHTML
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 4
			call asErrorHTML
			exit function
		case SQL_SUCCESS
	end select
	
	afGetTiku=true

end function
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　	: afGetTenpo() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　  : 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*  更新履歴  : 2009/06/26 Rev 9.6.26 複数店舗検索機能、閉店店舗非表示機能追加 by 大庭
'************************************************************************
Dim xStr	
Dim xIdx
	
	afGetTenpo = false		'戻り値初期化

	xStr =" SELECT M_店舗.企業CD,M_店舗.店舗CD,店舗名称,0 FROM M_店舗 "
	xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
	xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
	xStr = xStr & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "			
	xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " ELSE '9999/99/99' END)>='" & xstrStartDate & "' "
	
	xStr = xStr & " AND M_店舗.企業CD=" & aglngKigyoCd
	xStr = xStr & " AND M_店舗.店舗区分=0 "
	xStr = xStr & " UNION "
    xStr = xStr & " SELECT M_店舗.企業CD,M_店舗.店舗CD,店舗名称,M_店舗.企業CD FROM M_店舗 "
	xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
	xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
	xStr = xStr & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "			
	xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " ELSE '9999/99/99' END)>='" & xstrStartDate & "' "    
	xStr = xStr & " AND FCｻﾞｰ企業CD=" & aglngKigyoCd 
	xStr = xStr & " AND 店舗区分=0 "
	xStr = xStr & " ORDER BY 4,2 "
	
	'検索データの取得
	agstrTenpoResult = cfMkArraySearchData(xStr,agTenpoTotal,agTenpoTblData,false)		
	select case agstrTenpoResult
		case SQL_NG
		'Dbエラー時処理
			call csOutputLogTxt(err.number, "afGetTenpo(search.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			agintError = 99
			call asErrorHTML
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 5
			call asErrorHTML
			exit function
	end select

	afGetTenpo = true		'戻り値セット
	
end function
%>
<%
function afGetGatudo()
'************************************************************************
'*  関数名　　: function afGetGatudo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の月度取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim xIdx
Dim xStr 
Dim xstrTemp()
Dim xintTemp
Dim xstrTempDay
	
	afGetGatudo = false
	
	'決算日・月度ﾌﾗｸﾞ取得
	xStr = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,xintTemp,xstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetGatudo(search.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		agintError = 99
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		call asErrorHTML
		exit function
	end select
	
	call csGetGetudo(agstrSysDate,xstrTemp(0,0),xstrTemp(1,0),xstrMonth)					'対象月度取得
	call csGetGetudoDate(xstrMonth,xstrTemp(0,0),xstrTemp(1,0),xstrStartDate,xstrEndDate)	'対象日取得

	afGetGatudo = true
	

end function
%>
<%
	
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*  更新履歴  : 2009/06/26 Rev 9.6.26 複数店舗検索機能、閉店店舗非表示機能追加 by 大庭
'************************************************************************	
	Dim xIdx

' 企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"				'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"					'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"				'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agKigyoTblData,cgintFirst)						'配列セット(企業)
	call csMoveArray(agTenpoTblData,cgintSecond)						'配列セット(店舗)
	call csMakeSecondArray(agstrTenpoResult,agKigyoTotal,2,3,1,2)	'Java配列セット

' 企業 - 地区セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTiku"				'地区リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTiku"					'地区リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTiku"				'地区リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agKigyoTblData,cgintFirst)						'配列セット(企業)
	call csMoveArray(agTikuTblData,cgintSecond)						'配列セット(地区)
	call csMakeSecondArray(agstrTikuResult,agKigyoTotal,2,3,1,2)	'Java配列セット
	
' 企業 - 業態セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valGyotai"				'業態リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtGyotai"					'業態リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntGyotai"				'業態リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agKigyoTblData,cgintFirst)						'配列セット(企業)
	call csMoveArray(agGyotaiTblData,cgintSecond)					'配列セット(業態)
	call csMakeSecondArray(agstrGyotaiResult,agKigyoTotal,2,3,1,2)	'Java配列セット

	call csChgSecondListValue
%>

<!--HTML本文開始-->
	<body onload="afInnerHTML(0);" onunload="afjWinClose();">
		<form action="search.asp" method="POST" name="frmSearch" onsubmit="return false" target="fraSearch">
			<table ALIGN="center" WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<colgroup width="10%"></colgroup>
				<colgroup width="38%"></colgroup>
				<colgroup width="10%"></colgroup>
				<colgroup width="38%"></colgroup>
				<colgroup width="4%"></colgroup>
	
				<tr>
					<td NOWRAP height="25px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="5">
						<table width="100%" CELLSPACING="0" CELLPADDING="0">
							<tr>
								<td width="*" align="center">
									<font color="white">検索条件</font>						
								</td>
								<td width="80px" NOWRAP height="25px" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" >
									<input type="button" align="right" value="入力リセット" style="HEIGHT: 20px; WIDTH: 80px" id="reset1" name="reset1" onclick="afReset();" >
								</td>
							</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td NOWRAP height="25px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="1">
						<font color="white">企業名(E)</font>						
					</td>
					<td NOWRAP height="25px" align="center" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2" >
						<select name="selKigyo" style="width:100%;height:100%;" onchange="afChangSelKigyo();">
						<% call csMakeList(agKigyoTblData,0,1,null,true,agKigyoTotal)	%>
						</select>
					</td>
					<td bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
					</td>
				</tr>
				<tr height="68px">
					<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="1">
						<font color="white">業態名</font>
					</td>
					<td align="center" bgcolor="<% = MASTER_TABLE_FIELD %>"  colspan="1">
						<select name="selGyotai" size="3" multiple style="width:100%;height:100%;">
							<option value="NOSELECT">選択なし</option>
						</select>
					</td>
					<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2"  colspan="1">
						<font color="white">店舗名</font>
					<br><br>
					<input type="button" align="center" value="店舗検索" style="HEIGHT: 23px; WIDTH: 80px" name="btnSearchTenpo" onclick="csOpenTenpoSubWinS_multiChk('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=xstrStartDate%>',0,2,frmSearch.selKigyo.value)">
							
					</td>
					<td  align="center" bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan="2" colspan="2">
						<select name="selTenpo" size="7" multiple style="width:100%;height:100%;">
							<option value="NOSELECT">選択なし</option>
							
						</select>
					</td>								
				</tr>
				<tr height="68px">
					<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"  colspan="1">
						<font color="white">地区名</font>
					</td>
					<td align="center" bgcolor="<% = MASTER_TABLE_FIELD %>"  colspan="1">
						<select name="selTiku" size="3" multiple style="width:100%;height:100%;">
							<option value="NOSELECT">選択なし</option>
						</select>
					</td>
				</tr>

				<tr height="25px">
					<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" >
						<font color="white">対象期間</font>
					</td>
					<td colspan="4" id="TaisyoKikan" bgcolor="<% = MASTER_TABLE_FIELD %>">									
					</td>
				</tr>
				<input type="hidden" name="hidKikanFlg" value="0">
			</table>
		</form>

	</body>
</html>
<%	
call csOpenTenpoSubWinS_multiChk

End Sub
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
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gaf670/error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub

Sub asTaisyoKikanSet()
'************************************************************************
'*  関数名    : Sub asTaisyoKikanSet() 
'*  版数      : 001
'*  機能概要  : 日付HTML作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg){
var apstrHTML;
var apstrHTML_S;
var apstrHTML_E;
var apOnclick;


//対象期間開始日付
	//月度	
	if (apFlg==1){
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		for apintIdx = cint(Datepart("yyyy",xstrMonth)) - 3 to cint(Datepart("yyyy",xstrMonth))
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select> 年 ";
		apstrHTML_S = apstrHTML_S + "<select name='selMonth_S' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select> 月度 ";
	}
	//日
	if (apFlg==0){
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		for apintIdx = cint(Datepart("yyyy",agstrSysDate)) - 3 to cint(Datepart("yyyy",agstrSysDate))
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select> 年 ";
		apstrHTML_S = apstrHTML_S + "<select name='selMonth_S' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select> 月 ";
		apstrHTML_S = apstrHTML_S + "<select name='selDay_S' size='1'>";
<%		for apintIdx = 1 to 31
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select> 日 &nbsp;";
	}
	
//対象期間終了日付(システム日付)	
	apstrHTML_E = "<select name='selYear_E' size='1' " + apOnclick + ">";
	if (apFlg==1){
<%		for apintIdx = cint(Datepart("yyyy",xstrMonth)) - 3 to cint(Datepart("yyyy",xstrMonth))
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select> 年 ";
		apstrHTML_E = apstrHTML_E + "<select name='selMonth_E' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select> 月度 ";
	}
	if (apFlg==0){
<%		for apintIdx = cint(Datepart("yyyy",agstrSysDate)) - 3 to cint(Datepart("yyyy",agstrSysDate))
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select> 年 ";
		apstrHTML_E = apstrHTML_E + "<select name='selMonth_E' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>			apstrHTML_E = apstrHTML_E + "</select> 月 ";
			apstrHTML_E = apstrHTML_E + "<select name='selDay_E' size='1'>";
<%			for apintIdx = 1 to 31
%>				apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%			next
%>			apstrHTML_E = apstrHTML_E + "</select> 日 &nbsp;";
	}
	
		
	apstrHTML = apstrHTML_S + "   ～ " + apstrHTML_E;
	TaisyoKikan.innerHTML=apstrHTML;

//デフォルト値セット
	//対象期間開始日付
	if (apFlg==1){
		frmSearch.selYear_S.value=<% = Datepart("yyyy",xstrMonth)%>;
		frmSearch.selMonth_S.selectedIndex=<% = Datepart("m",xstrMonth)%>-1;
	}
	if (apFlg==0){
		frmSearch.selYear_S.value=<% = Datepart("yyyy",xstrStartDate)%>;
		frmSearch.selMonth_S.selectedIndex=<% = Datepart("m",xstrStartDate)%>-1;
		frmSearch.selDay_S.selectedIndex=<% = Datepart("d",xstrStartDate)%>-1;
	}
	//対象期間終了日付(システム日付)

	if (apFlg==1){
		frmSearch.selYear_E.value=<% = Datepart("yyyy",xstrMonth)%>;
		frmSearch.selMonth_E.selectedIndex=<% = Datepart("m",xstrMonth)%>-1;
	}
	if (apFlg==0){
		frmSearch.selYear_E.value=<% = Datepart("yyyy",agstrSysDate)%>;
		frmSearch.selMonth_E.selectedIndex=<% = Datepart("m",agstrSysDate)%>-1;
		frmSearch.selDay_E.selectedIndex=<% = Datepart("d",agstrSysDate)%>-1;
	}
	if (frmSearch.selKigyo.value=='NOSELECT'){
		frmSearch.btnSearchTenpo.disabled=true
	}else{
		frmSearch.btnSearchTenpo.disabled=false
	}
}


//-->
</script>
<%
End Sub
%>