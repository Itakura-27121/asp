<!-- kensaku.asp Rev 11.6.16 -->
<!--#INCLUDE FILE="../../../drillDown.asp"-->

<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************
%>

<%
'◆◆定数宣言◆◆
Const BACK_URL              = "../test/default.asp"

'◆◆変数宣言◆◆
Dim aplngKigyoCd			'所属企業CD
Dim aplngTenpoCd			'所属店舗CD
Dim apstrAllKigyoCd			'SVR企業CD
Dim apstrSessionID			'セッションID
Dim apintScreenId			'呼出元判別用CD(1:tar011 2:tar012 3:tar013)
Dim apstrProgFolder			'起動元ﾌｫﾙﾀﾞ名(tar010 or tar011 or tar012 or tar013)
Dim apstrSystemDateTime		'システム日付(年月日 時分秒)
Dim apintTenpoKbn			'店舗区分（0：店舗 1:本部）
Dim apintHizuke				'年月日度指定(1：年 2：月 3：日 )
Dim apintKikan				'日付範囲(0：単日指定 1：範囲指定)
Dim apstrSeniMotURL			'遷移元URL

Dim apstrToday				'当日度
Dim	apstrMonth				'今月度(M_企業ﾏｽﾀ)
Dim apstrShimeStartDate		'月度開始日(M_企業ﾏｽﾀ)
Dim apstrShimeEndDate		'月度終了日(M_企業ﾏｽﾀ)

Dim apstrMasterMonth		'今月度(企業ﾏｽﾀ)
Dim apstrMasterStartDate	'月度開始日(企業ﾏｽﾀ)
Dim apstrMasterEndDate		'月度終了日(企業ﾏｽﾀ)
Dim aglngKigyoCd			'引継企業CD
Dim aglngTenpoCd			'引継店舗CD
	
Dim agstrSysDate			'システム日付
Dim agstrDefYear			'システム日付-xTemp日(年)
Dim agstrDefMonth			'システム日付-xTemp日(月)
Dim agstrDefDay				'システム日付-xTemp日(日)
	
Dim agstrKessanM			'決算月
Dim agstrKessanD			'決算日
Dim agintNendoFlg			'年度ﾌﾗｸﾞ
Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
Dim agintKbn				'店舗区分【0：店舗 1：本部】
		
Dim agintError				'エラー処理コード

Dim agstrTNendo					'当年度
Dim agstrTGetsudo				'当月度
Dim agstrNendoS_Month			'初期表示範囲開始日(月)
Dim agstrNendoE_Month			'初期表示範囲終了日(月)
Dim agstrNendoS_Day				'初期表示範囲開始日(日)
Dim agstrNendoE_Day				'初期表示範囲終了日(日)

Dim agstrDateG_F				'対象期間月度FROM
Dim agstrDateG_T				'対象期間月度TO

%>

<%
Sub asMain_Kensaku()
'************************************************************************
'*  関数名　　: Sub asMain_Kensaku() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************

	'値設定
	aplngKigyoCd        = Session("Wk_ComCD")
	aplngTenpoCd        = Session("Wk_BrcCD")
	apstrSessionID      = Session.SessionID
	apstrProgFolder     = LCase(SESSION("PROCID"))
	apstrSystemDateTime = cfSetDatetime()
	apintScreenId       = Right(SESSION("PROCID"),1)

	'システム日付を取得(yyyy/mm/dd)
	agstrSysDate = Left(cfSetDatetime(),10)

	'DB接続
	If Not cfConnectDatabase() Then
		Call asEditError(99)
		Exit Sub
	End If

	If Cstr(apintScreenId) = 0 Then
		'店舗区分を取得
		If Not afGetTenpoKbn() Then Exit Sub
	Else
		apintTenpoKbn = "1"
	End If

	'閉店非表示基点日の取得
	If Not afGetMasterBaseDate() Then Exit Sub

	'月度を取得
	If Not afGet_Kessan() Then Exit Sub
	
	'店舗一覧をワークに登録
	Select Case cfCheckTenpoListMasterTable(CInt(Right(Session("PROCID"),1)), Session("Wk_ComCd"), Session("Wk_BrcCd"), Session("LOGONID"), apstrMasterStartDate, 9)
		Case SQL_DATA_NONE
			Call asEditError(99)
			Exit Sub
		Case SQL_NG
			Call asEditError(99)
			Exit Sub
	End Select
    Call csCreateTenpoMultiSearchIncludeHtml()
    
	'DB接続解除
	Call cfCloseDatabase()

	'html表示
	Call asMakeHtml_Kensaku()

End Sub
%>

<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn()
'*  版数　　　: 001
'*  機能概要　: 店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************
Dim xSql

	afGetTenpoKbn = False
	
	'店舗マスタからデータ取得
	xSql = ""
	xSql = xSql & " SELECT M_店舗.店舗区分"
	xSql = xSql & " FROM  M_店舗"
	xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
	xSql = xSql & " AND	  M_店舗.店舗CD = " & aplngTenpoCd

	Select Case cfGetSearchData(xSql,apintTenpoKbn,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Call asEditError(99)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Call asEditError(1)
			Exit Function
	End Select
	
	afGetTenpoKbn = True
	
End Function
%>

<%
Function afGetMasterBaseDate()
'************************************************************************
'*  関数名　　: Function afGetMasterBaseDate()
'*  版数　　　: 001
'*  機能概要　: 閉店非表示基点日の取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xSysDate

	afGetMasterBaseDate = False

	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetMasterBaseDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Call asEditError(99)
			Exit Function
	End Select

	'システム日付取得(yyyy/mm/dd)
	xSysDate = Left(cfSetDatetime(),10)

	Call csGetGetudo(xSysDate,xData(0,0),xData(1,0),apstrMasterMonth)	'月度取得
	Call csGetGetudoDate(apstrMasterMonth,xData(0,0),xData(1,0),apstrMasterStartDate,apstrMasterEndDate) '月度開始日取得

	afGetMasterBaseDate = True

End Function
%>
<%
function afGet_Kessan()
'************************************************************************
'*  関数名　　: function afGet_Kessan() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'************************************************************************
	Dim aplngTotalData				'検索データ総数
	Dim apstrTblData()				'検索結果データ
	Dim xTemp	
	Dim xCol
	Dim xSql
	
	afGet_Kessan = False

On Error Resume Next

	'M_企業より決算月・決算日を取得
	'SQL文
	xSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付"
	xSql = xSql & " From M_企業 LEFT JOIN M_企業修正 "
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD "
	xSql = xSql & " Where M_企業.企業CD=" & aplngKigyoCd & "" 
	
	
	'検索データの取得
	select case cfMkArraySearchData(xSql,aplngTotalData,apstrTblData,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'データ無し処理
		'ﾃﾞｰﾀ無し
			If Cstr(apintScreenId) = "0" Then
			'通常時はｴﾗｰ処理
				Call asEditError(2)
				Exit Function
			Else
			'ｼﾞｰ・ｻﾞｰ・SVR時は企業ﾏｽﾀの日付を設定
				apstrMonth          = apstrMasterMonth
				apstrShimeStartDate = apstrMasterStartDate
				apstrShimeEndDate   = apstrMasterEndDate
			End If		
		exit function
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(Err.Number, "afGet_Kessan(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
		call asEditError(1)
		exit function
	end select

	'決算日を求める	
	agstrKessanM = right("00" & apstrTblData(0,0),2)	'決算月
	agstrKessanD = right("00" & apstrTblData(1,0),2)	'決算日
	agintNendoFlg = cint(apstrTblData(2,0))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrTblData(3,0))	'月度ﾌﾗｸﾞ
		
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrTGetsudo)
	'年度を検索
	agstrTNendo = cfGetTaisyoNendo(agstrTGetsudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	'初期表示日付を算出
	if agintKbn = "1" then
		xCol = 4
	else
		xCol = 5
	end if
	
	if apstrTblData(xCol,0)="" or isNull(apstrTblData(xCol,0)) then
		xTemp = 0
	else
		xTemp = apstrTblData(xCol,0)
	end if
	agstrDefDay = Format(DateAdd("d",-1*cint(xTemp),agstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(agstrDefDay,agstrKessanD,agintGetudoFlg,agstrDefMonth)
	'初期表示年度を検索
	agstrDefYear = cfGetTaisyoNendo(agstrDefMonth,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	Call csGetGetudoDate(agstrDefMonth, agstrKessanD, agintGetudoFlg, agstrDateG_F, agstrDateG_T)
	
	afGet_Kessan = true
	
end function
%>
<%
Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Kensaku()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************
	Dim xIdx		'カウンタ
	Dim xStartY		'月度開始日(年)
    Dim xStartM		'月度開始日(月)
    Dim	xStartD		'月度開始日(日)
    Dim xKigyoTitle	'企業名ﾀｲﾄﾙ
	Dim xYear
	Dim xMonth
	Dim xDay
	Dim xRowSpan
	Dim xKensaku    '検索条件取得用(配列)
	Dim xBackFlg    '戻り遷移用
	Dim xDispCount  '画面遷移回数用
	Dim xCokkieCount'Cookie特定用
	Dim xKensakuOn  '検索実行判定
	Dim xBackurl    '戻り先URL
    Dim apintIdx
	Dim agintPageCount
	
	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if
	
	'検索実行フラグ取得
	if request("hidKensakuOn") <> "" then
	    xKensakuOn = request("hidKensakuOn")
	else
	    xKensakuOn = 0
	end if
			
    '画面遷移回数カウント,Cookie特定用カウント設定
	if request("hidDispCount") <> "" AND  xKensakuOn = 1 then
	    '検索実行の場合は変更なし
	    xDispCount = request("hidDispCount")
	    xCokkieCount = request("hidCookieCount")
	else if xBackFlg = 1 then
	       '戻り遷移時はカウント-1
	        xDispCount = cint(request("hidDispCount")) - 1
	        if request("hidCookieCount") = 0 then
	            'Cookie最大編数値は4のため、0→4に進む	        
				xCokkieCount = 4
			else
				xCokkieCount = cint(request("hidCookieCount")) -1
			end if
	     else 
	         if request("hidDispCount") <> "" then
	             if request("hidDispCount") < 4 then
	                '戻り遷移は最大5回までのため、最大値4まで設定
	                xDispCount = cint(request("hidDispCount")) + 1
	             else 
					xDispCount = request("hidDispCount")
	             end if
				 xCokkieCount = request("hidCookieCount")
	         else
	             xDispCount = 0
	             xCokkieCount = 0
	         end if
	     end if	    
	end if
			
	xYear  = Year(Now)
	xMonth = Month(Now)
	xDay   = Day(Now)
	
	'年度指定時　デフォルト値
	xYear  = Cint(DatePart("yyyy",apstrMonth))
	xMonth = Month(apstrMonth)

	'日付範囲指定時　開始日デフォルト時	
	xStartY = Cint(DatePart("yyyy",agstrDefYear))
	xStartM = Cint(DatePart("m",agstrDefMonth))
	xStartD = Cint(DatePart("d",apstrShimeStartDate))

	If Cstr(apintScreenId) = "1" Then
		xKigyoTitle = "企業名(R)"
	End If
	If Cstr(apintScreenId) = "2" Then
		xKigyoTitle = "企業名(E)"
	End If

	Call ckGetCookie(xBackFlg,xCokkieCount,xDispCount,xKensaku)
	
	'取得値を変数に設定
	apintHizuke = xKensaku("hidrdoHizuke")	
	apintKikan = xKensaku("hidrdoKikan")	
	apstrMasterStartDate = xKensaku("hidMasterStartDate")	
	aplngKigyoCd = xKensaku("hidKigyoCd")	
	aplngTenpoCd = xKensaku("hidTenpoCd")	
	apstrSessionID = xKensaku("hidSessionId")	
	apstrMonth = xKensaku("hidMonth")

	'戻り遷移先URL設定
	Response.Write "backurl = " & request("hidBackurl")
	if request("hidBackurl") <> "" then
	    apstrSeniMotURL = request("hidBackurl")
	else
	    apstrSeniMotURL = BACK_URL
	end if
	
	if request("hidDispCount") <> "" AND xKensakuOn <> 1 AND xBackFlg <> 1 then
	'通常画面遷移時は前の画面の値をGETした後に、カウントアップ
		    if request("hidCookieCount") = 4 then
	            'Cookie最大編数値は4のため、4→0に進む	        
				xCokkieCount = 0
			else
				xCokkieCount = Cint(xCokkieCount) + 1
			end if
    end if 
  	Response.Write xBackFlg & "," & xCokkieCount & "," &  xDispCount & "," & xBackurl
%>

<!--HTML本文開始-->
<div id="idMainWrapper">

<form action="../<%=apstrProgFolder%>/default.asp" method="POST" name="frmKensaku" onsubmit="return false" target="_self">

<!--検索条件ヘッダ-->
<div class="divKensakuFrame">
	<!--検索条件-->
	<table align="center" width="800px" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="cell_header" width="150px" rowspan="4">検索条件</td>
		<td nowrap HEIGHT="20px" width="250px" class="cell_field">
			<input type="radio" name="rdoHizuke" value="1" onclick="afInnerHTML(1);asjSetHizuke();"
			<%If Cstr(apintHizuke) = "1" then%>
			checked
			<%end if%>
			>年度
			<input type="radio" name="rdoHizuke" value="2" onclick="afInnerHTML(2);asjSetHizuke();"
			<%If Cstr(apintHizuke) = "2" then%>
			checked
			<%end if%>
			>月度
			<input type="radio" name="rdoHizuke" value="3" onclick="afInnerHTML(3);asjSetHizuke();"
			<%If apintHizuke = "" Or  Cstr(apintHizuke) = "3" then%>
			checked
			<%end if%>
	        >日
		</td>
<%'ｼﾞｰ・ｻﾞｰ
  If Cstr(apintScreenId) = "1" Or Cstr(apintScreenId) = "2" Then%>
		<td width="100px" class="cell_header" width="150px"><%=xKigyoTitle%></td>
		<td nowrap colspan="3" class="cell_field" width="250px">
			<select id="idKigyoSelector" name="selKigyoList" style="WIDTH:100%" align="left">
				<%Call csCreateKigyoListOptionHtml(true,0)%>
			</select>
		</td>
	<%ElseIf Cstr(apintScreenId) = "3" Then%>
	<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="0">
	<%call asMakeHtml_tenpo%>
	<%Else%>
	<%call asMakeHtml_tenpo%>
	<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="<%= aplngKigyoCd%>" />
	<%End If%>
    </tr>
	<tr>
		<td nowrap HEIGHT="20px" class="cell_field">
			<input type="radio" name="rdoKikan" value="0" onclick="asjSetHizuke(0);frmKensaku.hidrdoKikan.value=0;" ><font ID="FtKikan">単日指定</font>
			<input type="radio" name="rdoKikan" value="1" onclick="asjSetHizuke(1);frmKensaku.hidrdoKikan.value=1;"checked>範囲指定
		</td>
            <%'ｼﾞｰ・ｻﾞｰ
		      If Cstr(apintScreenId) = "1" Or Cstr(apintScreenId) = "2" Then		      
		          call asMakeHtml_tenpo
		      end if  
		    %>

	</tr>
	<tr>
		<td noWrap height="20px" class="cell_field">
			<div id="divNenHtmlFrom"></div>
		</td>
	</tr>
	<tr>
		<td noWrap height="20px" class="cell_field">
			<div id="divNenHtmlTo"></div>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap class="cell_header">支払明細出力順</td>
		<td nowrap class="cell_field">
			<input type="radio" name="rdoMeisaijun" value="1" onclick="frmKensaku.hidMeisaijun.value=this.value" checked>チケット優先
			<input type="radio" name="rdoMeisaijun" value="2" onclick="frmKensaku.hidMeisaijun.value=this.value">クレジット優先
			<input type="hidden" name="hidMeisaijun" value="1">
		</td>
	</tr>
	<tr height="22px">
		<td nowrap class="cell_header">出力内容</td>
		<td nowrap class="cell_field">
			<input type="radio" name="rdoShuturyoku" value="0" onclick="frmKensaku.hidShuturyoku.value=this.value" checked>店舗明細
			<input type="radio" name="rdoShuturyoku" value="1" onclick="frmKensaku.hidShuturyoku.value=this.value">総合計
			<input type="radio" name="rdoShuturyoku" value="2" onclick="frmKensaku.hidShuturyoku.value=this.value">店舗明細＋総合計
			<input type="hidden" name="hidShuturyoku" value="0">
		</td>
	</tr>
	</table>
<br>
	<!-- リセットボタン -->
	<img src="<%=G_CON_IMG_BTN_SUB_RESET%>" align="right" style="cursor:pointer;" alt="入力リセット"
	 onclick="reset();afInnerHTML('3');asjSetHizuke('1');">
</div>

	<input type="hidden" name="hidrdoHizuke" value="<%=apintHizuke%>">
	<input type="hidden" name="hidrdoKikan" value="<%=apintKikan%>">
	<input type="hidden" name="hidMasterStartDate" value="<%=apstrMasterStartDate%>">
	<input type="hidden" name="hidKigyoCd"	value="<%=aplngKigyoCd%>">
	<input type="hidden" name="hidTenpoCd"	value="<%=aplngTenpoCd%>">
	<input type="hidden" name="hidSessionId"value="<%=apstrSessionID%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=apintTenpoKbn%>">
	<input type="hidden" name="hidMonth"	value="<%=apstrMonth%>">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
	<input type="hidden" name="hidDispCount" value="<%=xDispCount%>">
	<input type="hidden" name="hidCookieCount" value="<%=xCokkieCount%>">
	<input type="hidden" name="hidBackflg" value="<%=xBackFlg%>">
	<input type="hidden" name="hidKensakuOn">
	<input type="hidden" name="hidPageCount"value="">
	<input type="hidden" name="hidNow"value="">
	<input type="hidden" name="selTnpo"value="">
	<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
	<input type="hidden" name="hidSysMonth" value="<% = right("00" & DatePart("m",now),2) %>">
	<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
	<input type="hidden" name="hidbackurl" value="<%= BACK_URL %>">
	<input type="hidden" name="hidSeniMot" value="<%= apstrSeniMotURL %>">
</form>

</div>

	<script Language="JavaScript">
	<!--
	
	afInnerHTML(3);
	afButtonvisible('<%=xDispCount%>');

function afButtonvisible(DispCount) {
    alert(DispCount);
	if (DispCount >= '1') {
		asSetPageBack(1);   //戻るボタン
	} else {
		asSetPageBack(0);   //戻るボタン	
	}
	
	if (<%=xKensakuOn%> == '1') {
		asSetDetail(1);   //戻るボタン
	} else {
		asSetDetail(0);   //戻るボタン	
	}
}

function afInnerHTML(apFlg)
{
//apFlg=1･･･年
//apFlg=2･･･月
//apFlg=3･･･日
var apstrHTML;
var apOnclick;
	//対象日FROM
	if (apFlg==3) {
		apOnclick="onchange='afGetYoubi_Start()'";
	}
	apstrHTML = "<select size='1' name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + " >";
	if (apFlg==1){
		<% for apintIdx = cint(agstrTNendo) - URIAGE_YEARRANGE to cint(agstrTNendo) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年度";
		JavaScript:document.getElementById("FtKikan").innerHTML = "単年指定";
	}else{
		if (apFlg==2){
		<%	for apintIdx = cint(left(agstrTGetsudo,4)) - URIAGE_YEARRANGE to cint(left(agstrTGetsudo,4)) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
		apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px'>";
		<%	for apintIdx = 1 to 12 %>
			apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next %>			
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
			JavaScript:document.getElementById("FtKikan").innerHTML = "単月指定";
		}else{
			<%	for apintIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
			<%	next %>	
		
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_Start()';>";
			<%	for apintIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
				apstrHTML = apstrHTML + "<select name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_Start()';>";
			<%	for apintIdx = 1 to 31 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
				apstrHTML= apstrHTML + "<img src='<%=G_CON_IMG_CALENDER%>' valign='middle' class='point imgCalender' alt='カレンダーを表示します'"
				apstrHTML= apstrHTML + " onclick=" + '"' + "csSetCalender('TaisyoFrom_Year','TaisyoFrom_Month','TaisyoFrom_Day','年月日(開始日)',null,afGetYoubi_Start,'<%=Clng(xStartY - 2)%>','<%=Clng(xStartY + 1)%>',10,100);" + '"' + ">"
				JavaScript:document.getElementById("FtKikan").innerHTML = "単日指定";
		}
	}

	apstrHTML = apstrHTML + "&nbsp;～　<br>";
	
    JavaScript:document.getElementById("divNenHtmlFrom").innerHTML = apstrHTML;

	//対象日TO
	if (apFlg==3) {
		apOnclick="onchange='afGetYoubi_End()'";
	}
	apstrHTML = "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + " >";

	if (apFlg==1){
		<%	for apintIdx = cint(agstrTNendo) - URIAGE_YEARRANGE to cint(agstrTNendo) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){
		<%	for apintIdx = cint(left(agstrTGetsudo,4)) - URIAGE_YEARRANGE to cint(left(agstrTGetsudo,4)) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";

		apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px'>";
		<%	for apintIdx = 1 to 12 %>
			apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next %>
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
		}else{
			<%	for apintIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
			<%	next %>	
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End()';>";
			<%	for apintIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
				apstrHTML = apstrHTML + "<select name='TaisyoTo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End()';>";
			<%	for apintIdx = 1 to 31 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiTo'></font>";
		        apstrHTML= apstrHTML + "<img src='<%=G_CON_IMG_CALENDER%>' name = 'CalTo' valign='middle' class='point imgCalender' alt='カレンダーを表示します'"
		        apstrHTML= apstrHTML + " onclick=" + '"' + "csSetCalender('TaisyoTo_Year','TaisyoTo_Month','TaisyoTo_Day','年月日(終了日)',null,afGetYoubi_End,'<%=Clng(datepart("yyyy",apstrToday)-2)%>','<%=Clng(datepart("yyyy",apstrToday)+1)%>',10,300);" + '"' + ">"
		}
	}
	JavaScript:document.getElementById("divNenHtmlTo").innerHTML = apstrHTML;
	
	if (apFlg==1){
		frmKensaku.TaisyoFrom_Year.value=<% = left(agstrDefYear,4) %>;
		frmKensaku.TaisyoTo_Year.value=<% = left(agstrDefYear,4) %>;
	}else{
		if (apFlg==2){
			frmKensaku.TaisyoFrom_Year.value="<% = left(agstrDefMonth,4) %>";
			frmKensaku.TaisyoFrom_Month.value="<% = right(agstrDefMonth,2) %>";
			frmKensaku.TaisyoTo_Year.value="<% = left(agstrDefMonth,4) %>";
			frmKensaku.TaisyoTo_Month.value="<% = right(agstrDefMonth,2) %>";
		}else{
			frmKensaku.TaisyoFrom_Year.value=<% = left(agstrDefDay,4) %>;
			frmKensaku.TaisyoFrom_Month.value="<% = mid(agstrDefDay,6,2) %>";
			frmKensaku.TaisyoFrom_Day.value="<% = right(agstrDefDay,2) %>";
			frmKensaku.TaisyoTo_Year.value=<% = left(agstrDefDay,4) %>;
			frmKensaku.TaisyoTo_Month.value="<% = mid(agstrDefDay,6,2) %>";
			frmKensaku.TaisyoTo_Day.value="<% = right(agstrDefDay,2) %>";
			afGetYoubi_Start();
			afGetYoubi_End();
		}
	}
	if (document.frmKensaku.rdoHizuke[0].checked==true){document.frmKensaku.hidrdoHizuke.value=1}
	if (document.frmKensaku.rdoHizuke[1].checked==true){document.frmKensaku.hidrdoHizuke.value=2}
	if (document.frmKensaku.rdoHizuke[2].checked==true){document.frmKensaku.hidrdoHizuke.value=3}

}

function asjSetHizuke(apFlg)
{
    if (apFlg == 0 ) {
        frmKensaku.hidrdoKikan.value = 0
        var xflg = 0
    } else if (apFlg == 1) {
         frmKensaku.hidrdoKikan.value = 1
        var xflg = 1   
    } else {
		xflg = frmKensaku.hidrdoKikan.value
	}
    
	if (xflg==0){
		var len;
		len = frmKensaku.rdoHizuke.length;
	
		for (var i = 0; i < len; i++) {
			if(frmKensaku.rdoHizuke[i].checked == true) {
				var  rdoHizuke = frmKensaku.rdoHizuke[i].value;
			}
		}
		if (rdoHizuke == 3) {
			frmKensaku.TaisyoTo_Day.disabled = true;
			frmKensaku.TaisyoTo_Month.disabled = true;		
		    apstrHTML= "<img src='<%=G_CON_IMG_CALENDER%>' id = 'CalTo' valign='middle' class='point imgCalender' alt='カレンダーを表示します'"
			frmKensaku.CalTo.src = "../../common_t/images/calender/calender_disabled.gif";
            document.getElementById("CalTo").onclick = new Function("");
		} else if (rdoHizuke == 2) {
			frmKensaku.TaisyoTo_Month.disabled = true;		
		}
		frmKensaku.TaisyoTo_Year.disabled = true;
		frmKensaku.hidrdoHizuke.value =0		
	} else {
		var len;
		len = frmKensaku.rdoHizuke.length;
	
		for (var i = 0; i < len; i++) {
			if(frmKensaku.rdoHizuke[i].checked == true) {
				var  rdoHizuke = frmKensaku.rdoHizuke[i].value;
			}
		}
		if (rdoHizuke == 3) {
			frmKensaku.TaisyoTo_Day.disabled = false;
			frmKensaku.TaisyoTo_Month.disabled = false;		
			frmKensaku.CalTo.src = "../../common_t/images/calender/calender.gif";
			document.getElementById("CalTo").onclick = new Function("csSetCalender('TaisyoTo_Year','TaisyoTo_Month','TaisyoTo_Day','年月日(終了日)',null,afGetYoubi_End,'<%=Clng(datepart("yyyy",apstrToday)-2)%>','<%=Clng(datepart("yyyy",apstrToday)+1)%>',10,300);");
		} else if (rdoHizuke == 2) {
			frmKensaku.TaisyoTo_Month.disabled = false;		
		}
		frmKensaku.TaisyoTo_Year.disabled = false;		
		frmKensaku.hidrdoHizuke.value =1		
	}
	if (document.frmKensaku.rdoKikan[0].checked==true){document.frmKensaku.hidrdoKikan.value=0}
	if (document.frmKensaku.rdoKikan[1].checked==true){document.frmKensaku.hidrdoKikan.value=1}

	
}
	//-->	
	</script>
<%
End Sub
%>
<%
Sub asMakeHtml_tenpo()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Kensaku()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************	
    Dim xRowSpan

    If Cstr(apintScreenId) = "1" Or Cstr(apintScreenId) = "2" Then   
		xRowSpan = "rowspan='5'"
	else
		xRowSpan = "rowspan='6'"	
	End If

%>
<%'本部
  If (apintTenpoKbn = "1") Then%>
	<td nowrap class="cell_header" width="150px" <%=xRowSpan%>>
			<table width="100%" border="0" cellpadding="0" cellspacing="0">
			<tr class="cell_header_search TenpoSearchAreaOpener">
				<td align="left">店舗名</td>
				<td align="right">
					<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
				</td>
				<td width="10px"></td>
			</tr>
			</table>
		</td>
		<td nowrap class="cell_field" width="250px" <%=xRowSpan%>>
			<select id="idTenpoSelector" name="selTenpo" style="width:100%;height:100%;" multiple size="3">
			</select>
		</td>
	<%Else%>
	<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex()%>">
<%End If%>
<%
End Sub
%>