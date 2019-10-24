<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  版数            : 001
'*  機能概要        : 検索部表示
'*  備考            :
'*  更新履歴        : 2010/03/03 Ver 10.3.3 FCｼﾞｰ対応(gar490より移行)  by 後藤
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
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmSearch.TaisyoFrom_Year", _
					"document.frmSearch.TaisyoFrom_Month", _
					"document.frmSearch.TaisyoFrom_Day","YoubiFrom" %>					
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmSearch.TaisyoTo_Year", _
					"document.frmSearch.TaisyoTo_Month", _
					"document.frmSearch.TaisyoTo_Day","YoubiTo" %>				
	return true;
}

//対象期間チェック
function afTaisyoChk()
{
	//年
	if (frmSearch.rdoJyoken[0].checked){
		//対象年(From,To)大小比較チェック
		if (frmSearch.TaisyoFrom_Year.value > frmSearch.TaisyoTo_Year.value){
			alert("範囲指定が誤っています");
			return false;
		}
	}
	//月	
	if (frmSearch.rdoJyoken[1].checked){
		if (frmSearch.TaisyoFrom_Year.value + "/" + frmSearch.TaisyoFrom_Month.value > frmSearch.TaisyoTo_Year.value + "/" + frmSearch.TaisyoTo_Month.value) {
			alert("範囲指定が誤っています");
			return false;
		}	
	}
		
	//日	
	if (frmSearch.rdoJyoken[2].checked){
		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmSearch.TaisyoFrom_Year", "frmSearch.TaisyoFrom_Month", "frmSearch.TaisyoFrom_Day" %>
		<% csChkDate "frmSearch.TaisyoTo_Year", "frmSearch.TaisyoTo_Month", "frmSearch.TaisyoTo_Day" %>
		//対象年月日(From,To)大小比較チェック
		<% csDatecompare "frmSearch.TaisyoFrom_Year", "frmSearch.TaisyoFrom_Month", "frmSearch.TaisyoFrom_Day", _
						 "frmSearch.TaisyoTo_Year","frmSearch.TaisyoTo_Month","frmSearch.TaisyoTo_Day" %>	
	}
	
	if (frmSearch.rdoTenpoTani[3].checked==false){
		//選択ﾁｪｯｸ
		if (frmSearch.selMeisaiList.value==''){
			alert("店舗を選択してください")
			return false;}
	}
	
	return true;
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
	
'◆ 変数宣言 ◆
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
	
Dim apstrSysDate			'システム日付
Dim apstrDefYear			'システム日付-xTemp日(年)
Dim apstrDefMonth			'システム日付-xTemp日(月)
Dim apstrDefDay				'システム日付-xTemp日(日)
	
Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrTenpoData()		'店舗検索結果データ
Dim aglngTenpoCnt			'店舗検索データ総数
Dim apstrTenpoResult		'検索結果フラグ
Dim apstrGyotaiData()		'業態検索結果データ
Dim aglngGyotaiCnt			'業態検索データ総数
Dim apstrGyotaiResult		'検索結果フラグ
Dim apstrChikuData()		'地区検索結果データ
Dim aglngChikuCnt			'地区検索データ総数
Dim apstrChikuResult		'検索結果フラグ
Dim apstrNoSelectTenpoData	'店舗検索結果データ


Dim apstrNendoS_Month		'初期表示範囲開始日(月)
Dim apstrNendoE_Month		'初期表示範囲終了日(月)
Dim apstrNendoS_Day			'初期表示範囲開始日(日)
Dim apstrNendoE_Day			'初期表示範囲終了日(日)
'2006/05/22 Ver 6.5.26 by T.Yoshimura----BEGIN
Const WIDTH_TABLE_FRMKENSAKU = "695px"
'2006/05/22 Ver 6.5.26 by T.Yoshimura----END

'2009/05/07:ADD-start by katahira
Dim apstrZeinuki
'2009/05/07:ADD-end by katahira	
Dim apstrKitenbi		        '基点日
Dim apintFcKubun		        'FC区分
Dim apintLength		            '店舗ｺｰﾄﾞ長

	'メイン
	call asMain
	call cfCloseDatabase

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain() 
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/05/18 Ver 001 版数を001とする  by 山村
'*            　: 2009/05/07 Ver 9.5.7  税抜原価率計算対応 by 片平
'*          　  : 2009/06/08 Rev 9.6.8  FC区分/店舗コード長追加 by 北原
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	'システム日付を取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	'FC区分
	apintFcKubun = 1
	'店舗コード長
	apintLength  = 12
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if

	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		exit sub
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		exit sub
	end if

	'M_業態を検索し、データを配列に格納
	if Not(afGetGyotaiM) then
		exit sub
	end if
	
	'M_地区を検索し、データを配列に格納
	if Not(afGetChikuM) then
		exit sub
	end if
	
'2009/05/07:ADD-start by katahira
	xStr = "select 売上金額税抜計算区分 " 
	xStr = xStr & "from M_企業修正 " 
	xStr = xStr & "where M_企業修正.企業CD = " & apFcOwnerKigyoCd
	
	objRS.Open xStr,objConn
	
	if err<>0 then
	'Dbエラー時処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar161")
		exit sub
	end if

	if objRS.EOF then
	'データ無し処理
		call asErrorHTML(1)
		exit sub
	else
		apstrZeinuki = objRS("売上金額税抜計算区分")			'店舗名称
	end if
'2009/05/07:ADD-end by katahira	
	
	
	'日付HTMLセット
	call asMakeMonth
	call asMakeHTML()

end sub
%>
	

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML() 
'*  版数        : 001
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/06/10 Ver 001 版数を001とする  by 山村
'*              : 2006/05/22 Rev 6.5.26 メニューグループ単位のABC分析 by T.Yoshimura
'************************************************************************

	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	cgstrSecondValueNm	= "valGyotai"								'業態リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtGyotai"									'業態リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntGyotai"								'業態カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrGyotaiData,cgintSecond)					'配列セット(業態)
	call csMakeSecondArray(apstrGyotaiResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	cgstrSecondValueNm	= "valChiku"								'地区リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtChiku"									'地区リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntChiku"								'地区カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrChikuData,cgintSecond)					'配列セット(地区)
	call csMakeSecondArray(apstrChikuResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue

%>
<!--HTML本文開始-->
<body onload="afInnerHTML(3);afListHTML(1);" onunload="afjWinClose();">
	<form action="crw.asp" method="POST" name="frmSearch" onsubmit="return false" target="fraPreview">
	<table align="center" width="100%" height="100%">
	<tr align="center"><td align="center">
	<!--検索条件ヘッダ-->
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----MODIFY  [WIDTH="620px"] => [WIDTH="% = WIDTH_TABLE_FRMKENSAKU %"] %>
	<table ALIGN="center" WIDTH="<% = WIDTH_TABLE_FRMKENSAKU %>" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
	 bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr height="23px">
		<td WIDTH="90px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">出力順</font></td>
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----MODIFY  [WIDTH="620px"] => [WIDTH="% = WIDTH_TABLE_FRMKENSAKU %"] %>
		<td width="230px" bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="radio" value="1" name="rdoSort" checked>金額順
			<input type="radio" value="2" name="rdoSort">数量順
			<input type="radio" value="3" name="rdoSort">粗利順</td>
		<td WIDTH="65px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">ランク選択</font></td>
		<td width="160px" bgcolor="<% = SELL_TABLE_FIELD %>">
			<select name="selRankList" style="WIDTH:80px">
				<option value="NOSELECT" selected>選択なし</option>
				<option value="A">A</option>
				<option value="B">B</option>
				<option value="C">C</option>
			</select></td>
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----DELETE  [width="105px"] %>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" align="center">
			<input type="button" value="入力リセット" style="WIDTH: 100%" id="reset1" name="btnReset" 
			 onclick="reset();afInnerHTML(3);afListHTML(1);afjWinClose()"></td></tr>
	<tr height="23px">
		<td bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">検索条件</font></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="radio" value="1" name="rdoJyoken" onclick="afInnerHTML(1);">年度
			<input type="radio" value="2" name="rdoJyoken" onclick="afInnerHTML(2);">月度
			<input type="radio" value="3" name="rdoJyoken" onclick="afInnerHTML(3);" checked>日</td>
		<td bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
			<font color="white">対象期間</font></td>	
		<td width="265px" bgcolor="<% = SELL_TABLE_FIELD %>" rowspan="2" colspan="2" id="idTaisyo"></td></tr>
	<tr height="23px">
		<td bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">出力ﾊﾟﾀｰﾝ</font>	</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="radio" value="1" name="rdoPrevTani" checked>メニュー別
			<input type="radio" value="2" name="rdoPrevTani">部門別
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----BEGIN %>
			<input type="radio" value="3" name="rdoPrevTani">グループ別
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----END %>
		</td></tr>
	<tr height="45px">
		<td bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">出力区分</font></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>">
			<input onclick="afListHTML(1);" type="radio" value="1" name="rdoTenpoTani" checked>地区別
			<input onclick="afListHTML(2);" type="radio" value="2" name="rdoTenpoTani">業態別<BR>
			<input onclick="afListHTML(3);" type="radio" value="3" name="rdoTenpoTani">店舗別
			<input onclick="afListHTML(4);" type="radio" value="4" name="rdoTenpoTani">総合計</td>
		<td colspan="3" rowspan="2" id="idSel"></td></tr>
	<tr height="23px">
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font></td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left" 
			 onchange="afChgKigyo();afjWinClose();">
<%
		call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)
%>	
			</select></td></tr>
			
<%
	'2009/05/07:ADD-start by katahira
	if apstrZeinuki = "1" then
%>
	
	<table ALIGN="center" WIDTH="<% = WIDTH_TABLE_FRMKENSAKU %>" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">	
		<tr>
			<td WIDTH="90px" bgcolor="<% = SELL_TABLE_TITLE %>" >
				<font color="white">売上金額</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="checkbox" name="chkZeinukiKbn" onclick="if(chkZeinukiKbn.checked==true){chkZeinukiKbn.value = 1;}">税抜き計算&nbsp&nbsp&nbsp&nbsp※【売上金額】税込⇒税抜への変換
			</td>
		</tr>
	</table>	
<%	
	end if
	'2009/05/07:ADD-end by katahira	
%>		
			
	</table></td></tr>

	</table>

		<input type="hidden" name="hidSentakuKbn" value="0">
		<input type="hidden" name="hidPrevFlg">
		<input type="hidden" name="hidSelectKigyoCd" value=0 >
		<input type="hidden" name="hidTenpoData" value="<% = apstrNoSelectTenpoData %>">
	</form>
	
</body>
</html>
<%
	call csOpenTenpoSubWinS_multiChk
End Sub
%>


<%
function afGetKigyoM()
'************************************************************************
'*  関数名      : afGetKigyoM() 
'*  版数        : 001
'*  機能概要    : 検索条件の企業データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : FCｻﾞｰ企業を検索
'*  更新履歴    : 2004/06/10 Ver 001 版数を001とする  by 山村
'*              : 2010/03/03 Ver 10.3.3 FCｼﾞｰ対応(ｻﾞｰ企業取得)  by 後藤
'************************************************************************
Dim xSql 
Dim xstrKessanM			'決算月
Dim xstrKessanD			'決算日
Dim xintNendoFlg		'年度ﾌﾗｸﾞ
Dim xintGetudoFlg		'月度ﾌﾗｸﾞ
	
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT 0,'選択なし',決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,0 FROM M_企業 WHERE 企業CD=" & apFcOwnerKigyoCd
	xSql = xSql & " UNION SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正" 
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)		
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar161")
		exit function
	case SQL_SUCCESS
		if aglngKigyoCnt<2 then
			call asErrorHTML(1)
			exit function
		end if	
	end select

	'決算日を求める
	xstrKessanM = cfZeroFmt(apstrKigyoData(2,1),2)	'決算月
	xstrKessanD = cfZeroFmt(apstrKigyoData(3,1),2)	'決算日
	xintNendoFlg = cint(apstrKigyoData(4,1))		'年度ﾌﾗｸﾞ
	xintGetudoFlg = cint(apstrKigyoData(5,1))		'月度ﾌﾗｸﾞ

	if apstrKigyoData(6,1)="" or isNull(apstrKigyoData(6,1)) then
		apstrKigyoData(6,1) = 0
	end if
	apstrDefDay = Format(DateAdd("d",-1*cint(apstrKigyoData(6,1)),apstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,xstrKessanD,xintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,xstrKessanM,xstrKessanD,xintNendoFlg,xintGetudoFlg)
	
	
	'閉店の基点日を求める
	Dim xTempMonth
	Dim xTempTo
	
	call csGetGetudo(format(now(),"yyyy/mm/dd"),cint(apstrKigyoData(3,0)),cint(apstrKigyoData(5,0)),xTempMonth)
	call csGetGetudoDate(xTempMonth,cint(apstrKigyoData(3,0)),cint(apstrKigyoData(5,0)),apstrKitenbi,xTempTo)
	
	
	afGetKigyoM = true	'戻値セット
	
end function
%>


<%
function afGetTenpoM()
'************************************************************************
'*  関数名      : afGetTenpoM() 
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2004/06/10 Ver 001 版数を001とする  by 山村
'*  更新履歴    : 2009/05/07 Ver 9.5.7 閉店店舗対応 by 片平
'************************************************************************
Dim xSql
Dim xTo
Dim xIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	
	afGetTenpoM = false		'戻り値初期化
	
	'apstrKitenbi = format(now(),"yyyy/mm/dd")
	
	'SQL文作成

'2009/05/07:UPD-start by katahira
'	xSql = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
'	xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	xSql = xSql & " UNION SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
'	xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	xSql = xSql & " ORDER BY 1,2"

				'閉店対応
	xSql = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & ",店舗名称 FROM M_店舗 "
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE  (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "'"	
	xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " UNION SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & ",店舗名称 FROM M_店舗 "
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "'"	
	xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " ORDER BY 1,2"					
'2009/05/07:UPD-end by katahira	


	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xSql,aglngTenpoCnt,apstrTenpoData,false)		
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar161")
		exit function
	end select
	
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	apstrNoSelectTenpoData = ""
	for xIndex = 0 to aglngTenpoCnt-1
		If apstrNoSelectTenpoData <> "" Then
			apstrNoSelectTenpoData = apstrNoSelectTenpoData + ","
		End If
		apstrNoSelectTenpoData = apstrNoSelectTenpoData & right("0000" & apstrTenpoData(1,xIndex),4)
	next

	afGetTenpoM = true		'戻り値セット
	
end function
%>

<%
function afGetGyotaiM()
'************************************************************************
'*  関数名      : afGetGyotaiM() 
'*  版数        : 001
'*  機能概要    : 検索条件の業態データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2004/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	
	
	afGetGyotaiM = false		'戻り値初期化
	
	'SQL文作成
	xSql = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,M_業態.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_業態.業態CD),4)"
	xSql = xSql & ",業態名称 FROM M_店舗 INNER JOIN M_業態"
	xSql = xSql & " ON M_店舗.企業CD=M_業態.企業CD AND M_店舗.業態CD=M_業態.業態CD"
	xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " UNION SELECT M_業態.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_業態.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_業態.業態CD),4)"
	xSql = xSql & ",業態名称 FROM M_店舗 INNER JOIN M_業態"
	xSql = xSql & " ON M_店舗.企業CD=M_業態.企業CD AND M_店舗.業態CD=M_業態.業態CD"
	xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " ORDER BY 1,2"
	'検索データの取得
	apstrGyotaiResult = cfMkArraySearchData(xSql,aglngGyotaiCnt,apstrGyotaiData,false)		
	select case apstrGyotaiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(3)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetGyotaiM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar161")
		exit function
	end select
	
	afGetGyotaiM = true		'戻り値セット
	
end function
%>
<%
function afGetChikuM()
'************************************************************************
'*  関数名      : afGetChikuM() 
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2004/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	
	
	afGetChikuM = false		'戻り値初期化
	
	'SQL文作成
	xSql = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,M_地区.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_地区.地区CD),4)"
	xSql = xSql & ",地区名称 FROM M_店舗 INNER JOIN M_地区"
	xSql = xSql & " ON M_店舗.企業CD=M_地区.企業CD AND M_店舗.地区CD=M_地区.地区CD"
	xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " UNION SELECT M_地区.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_地区.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_地区.地区CD),4)"
	xSql = xSql & ",地区名称 FROM M_店舗 INNER JOIN M_地区"
	xSql = xSql & " ON M_店舗.企業CD=M_地区.企業CD AND M_店舗.地区CD=M_地区.地区CD"
	xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " ORDER BY 1,2"

	'検索データの取得
	apstrChikuResult = cfMkArraySearchData(xSql,aglngChikuCnt,apstrChikuData,false)		
	select case apstrChikuResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(4)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetChikuM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar161")
		exit function
	end select
	
	afGetChikuM = true		'戻り値セット
	
end function
%>


<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名      : asErrorHTML() 
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成	
%>
<script language="JavaScript">
<!--
function ajSetHTML()
{
	top.location.href = "../gar160/error.asp?errorCd=<% = pErrCd %>";
}
//-->
</script>

<body onload="ajSetHTML();"></body>

</html>

<%	
end sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名      : asMakeMonth() 
'*  版数        : 001
'*  機能概要    : 日付HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
//apFlg=1･･･年
//apFlg=2･･･月
//apFlg=3･･･日
var xjHTML;
var xjOnChange;

	//対象日FROM
	if (apFlg==3){
		xjOnChange="onchange='afGetYoubiFrom();afGetYoubiTo();'";}
	else{
		xjOnChange="";}
		
	xjHTML = "<select name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + xjOnChange + ">";
	if (apFlg==1){
<%		for xIdx = cint(apstrDefYear) - URIAGE_YEARRANGE to cint(apstrDefYear) %>
			xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%		next %>	
		xjHTML = xjHTML + "</select>年度&nbsp;";
	}else{
		if (apFlg==2){		
<%		for xIdx = cint(left(apstrDefMonth,4)) - URIAGE_YEARRANGE to cint(left(apstrDefMonth,4)) %>
			xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%		next %>	
		xjHTML = xjHTML + "</select>年&nbsp;";
		xjHTML = xjHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";

<%			for xIdx = 1 to 12 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>			
			xjHTML = xjHTML + "</select>月度&nbsp;";
		}else{
<%			for xIdx = cint(left(apstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(apstrSysDate,4)) %>
				xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%			next %>		
			xjHTML = xjHTML + "</select>年&nbsp;";
			xjHTML = xjHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";
<%			for xIdx = 1 to 12 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>
				xjHTML = xjHTML + "</select>月&nbsp;";
				xjHTML = xjHTML + "<select name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";
<%			for xIdx = 1 to 31 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>
				xjHTML = xjHTML + "</select>日&nbsp;<font id='YoubiFrom'></font>";
		}
	}
	xjHTML = xjHTML + "&nbsp;～<br>";
	
	//対象日TO
	xjHTML = xjHTML + "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + xjOnChange + ">";

	if (apFlg==1){
<%		for xIdx = cint(apstrDefYear) - URIAGE_YEARRANGE to cint(apstrDefYear) %>
			xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%		next %>	
		xjHTML = xjHTML + "</select>年度&nbsp;";
	}else{
		if (apFlg==2){		
<%		for xIdx = cint(left(apstrDefMonth,4)) - URIAGE_YEARRANGE to cint(left(apstrDefMonth,4)) %>
			xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%		next %>	
		xjHTML = xjHTML + "</select>年&nbsp;";
		xjHTML = xjHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";

<%			for xIdx = 1 to 12 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>			
			xjHTML = xjHTML + "</select>月度&nbsp;";
		}else{
<%			for xIdx = cint(left(apstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(apstrSysDate,4)) %>
				xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%			next %>		
			xjHTML = xjHTML + "</select>年&nbsp;";
			xjHTML = xjHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";
<%			for xIdx = 1 to 12 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>
				xjHTML = xjHTML + "</select>月&nbsp;";
				xjHTML = xjHTML + "<select name='TaisyoTo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";
<%			for xIdx = 1 to 31 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>
				xjHTML = xjHTML + "</select>日&nbsp;<font id='YoubiTo'></font>";
		}
	}
	idTaisyo.innerHTML=xjHTML;
	if (apFlg==1){
		frmSearch.TaisyoFrom_Year.value=<% = left(apstrDefYear,4) %>;
		frmSearch.TaisyoTo_Year.value=<% = left(apstrDefYear,4) %>;
	}else{
		if (apFlg==2){
			frmSearch.TaisyoFrom_Year.value="<% = left(apstrDefMonth,4) %>";
			frmSearch.TaisyoFrom_Month.value="<% = right(apstrDefMonth,2) %>";
			frmSearch.TaisyoTo_Year.value="<% = left(apstrDefMonth,4) %>";
			frmSearch.TaisyoTo_Month.value="<% = right(apstrDefMonth,2) %>";
		}else{
			frmSearch.TaisyoFrom_Year.value=<% = left(apstrDefDay,4) %>;
			frmSearch.TaisyoFrom_Month.value="<% = mid(apstrDefDay,6,2) %>";
			frmSearch.TaisyoFrom_Day.value="<% = right(apstrDefDay,2) %>";
			frmSearch.TaisyoTo_Year.value=<% = left(apstrDefDay,4) %>;
			frmSearch.TaisyoTo_Month.value="<% = mid(apstrDefDay,6,2) %>";
			frmSearch.TaisyoTo_Day.value="<% = right(apstrDefDay,2) %>";
			afGetYoubiFrom();
			afGetYoubiTo();
		}
	}
}

function afListHTML(apFlg)
{
	var xjHTML;

	var jKigyoCd;
	if(frmSearch.hidSelectKigyoCd.value=='NOSELECT'){
		jKigyoCd=''
	}else{
		jKigyoCd=frmSearch.hidSelectKigyoCd.value
	}

	xjHTML = "<table ALIGN='center' frame=void WIDTH='100%' HEIGHT='100%' BORDER='1' CELLSPACING='1' CELLPADDING='0' bordercolor='<% = BUYING_TABLE_BORDERCOLOR %>' bordercolordark='<% = SELL_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = SELL_TABLE_BORDERCOLORLIGHT %>'>"
	switch(apFlg){
	//地区選択時
	case 1:		
		xjHTML = xjHTML + "<tr height='23px'>"
		xjHTML = xjHTML + "<td width='65px' bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xjHTML = xjHTML + "<font color='white'>地区名称</font></td>"
		xjHTML = xjHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>' colspan='2'>"
		xjHTML = xjHTML + "<select name='selMeisaiList' style='width:100%'></select></td></tr>"
		xjHTML = xjHTML + "<tr height='*'>"
		xjHTML = xjHTML + "<td bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xjHTML = xjHTML + "<font color='white'>帳票選択</font></td>"
		xjHTML = xjHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>' colspan='2'>"
		xjHTML = xjHTML + "<input type='radio' value='0' name='rdoList' checked onclick='frmSearch.hidSentakuKbn.value=this.value'>店舗明細"
		xjHTML = xjHTML + "<input type='radio' value='1' name='rdoList' onclick='frmSearch.hidSentakuKbn.value=this.value'>合計のみ</td></tr>"
		break;
	//業態選択時
	case 2:		
		xjHTML = xjHTML + "<tr height='23px'>"
		xjHTML = xjHTML + "<td width='65px' bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xjHTML = xjHTML + "<font color='white'>業態名称</font></td>"
		xjHTML = xjHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>' colspan='2'>"
		xjHTML = xjHTML + "<select name='selMeisaiList' style='width:100%'></select></td></tr>"
		xjHTML = xjHTML + "<tr height='*'>"
		xjHTML = xjHTML + "<td bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xjHTML = xjHTML + "<font color='white'>帳票選択</font></td>"
		xjHTML = xjHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>' colspan='2'>"
		xjHTML = xjHTML + "<input type='radio' value='0' name='rdoList' checked onclick='frmSearch.hidSentakuKbn.value=this.value'>店舗明細"
		xjHTML = xjHTML + "<input type='radio' value='1' name='rdoList' onclick='frmSearch.hidSentakuKbn.value=this.value'>合計のみ</td></tr>"
		break;
	//店舗選択時
	case 3:		

		xjHTML = xjHTML + "<tr height='100%'>"
		xjHTML = xjHTML + "<td width='65px' bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xjHTML = xjHTML + "<font color='white'>店舗名称</font></td>"
		xjHTML = xjHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>'>"
		xjHTML = xjHTML + "<select name='selMeisaiList' style='width:100%' size=4 multiple></select></td>"
		
		//20090609 add start by kita		
		xjHTML = xjHTML + "<td  width='70px' bgcolor='<% = SELL_TABLE_FIELD %>'>"
		xjHTML = xjHTML + "<input align='center' type='button' width='100px' name='btnTenpo' value='店舗検索' "
		xjHTML = xjHTML + "    onclick='afjWinClose();asOpenTenpoSubWinS_multiChk();'></td>"
		//20090609 add end by kita
		xjHTML = xjHTML + "</tr>"
		break;
	default :	
		xjHTML = xjHTML + "<tr height='*'>"
		xjHTML = xjHTML + "<td width='65px' bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xjHTML = xjHTML + "<font color='white'>帳票選択</font></td>"
		xjHTML = xjHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>' colspan='3'>"
		xjHTML = xjHTML + "<input type='radio' value='0' name='rdoList' disabled onclick='frmSearch.hidSentakuKbn.value=this.value'>店舗明細"
		xjHTML = xjHTML + "<input type='radio' value='1' name='rdoList' checked onclick='frmSearch.hidSentakuKbn.value=this.value'>合計のみ</td></tr>"
		break;
	}	
	xjHTML = xjHTML + "</table>";
	idSel.innerHTML=xjHTML;
	if (apFlg<3){
		frmSearch.rdoList[frmSearch.hidSentakuKbn.value].checked=true;
	}
	afChgKigyo();
	afjWinClose();
}

//店舗検索ｻﾌﾞｳｲﾝﾝﾄﾞｳOPEN	
function asOpenTenpoSubWinS_multiChk(){

	var jKigyoCd
	if(frmSearch.hidSelectKigyoCd.value==0){
		jKigyoCd=''
	}else{
		jKigyoCd=frmSearch.hidSelectKigyoCd.value;
	}

	csOpenTenpoSubWinS_multiChk('frmSearch.selMeisaiList',<%=apFcOwnerKigyoCd%>,'<%=apstrKitenbi%>',0,<%=apintFcKubun%>,jKigyoCd,undefined,<%=apintLength%>)
}

function afChgKigyo()
{
var xIndex
	if (frmSearch.rdoTenpoTani[0].checked) {
	//地区別
		csChgSecondListValue(frmSearch.selMeisaiList,frmSearch.selKigyoList.selectedIndex,null,false,true,valChiku,txtChiku,cntChiku)
	}
	if (frmSearch.rdoTenpoTani[1].checked) {
	//業態別
		csChgSecondListValue(frmSearch.selMeisaiList,frmSearch.selKigyoList.selectedIndex,null,false,true,valGyotai,txtGyotai,cntGyotai)
	}
	if (frmSearch.rdoTenpoTani[2].checked) {
	//店舗別
		csChgSecondListValue(frmSearch.selMeisaiList,frmSearch.selKigyoList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
		xIndex = frmSearch.selKigyoList.selectedIndex;
		if (xIndex!=0){
			frmSearch.hidSelectKigyoCd.value=frmSearch.selKigyoList[xIndex].value;
			//document.frmSearch.btnTenpo.disabled=false;
		}else{
			frmSearch.hidSelectKigyoCd.value=0;
			//document.frmSearch.btnTenpo.disabled=true;
		}
	}
}
//-->
</script>
<%
end sub
%>
