<!-- list.asp Rev 11.5.9 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<%
'************************************************************************
'*	ファイル名　: list.asp
'*  版数　　　　: 001
'*  機能概要　　: 検索結果を表示
'*  備考　　　　:
'*  更新履歴　　: 2011/05/09 Ver 001 版数を001とする by 神田
'************************************************************************
%>

<%
	'結果出力
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

'◆◆変数宣言◆◆
Dim aplngKigyoCd		'企業CD
Dim apstrToday			'本日度
Dim	apstrMonth			'今月度
Dim	apstrMonthPA		'今月度PA
Dim apstrTenpoNm		'店舗

Dim apstrShimeDay		'勤怠締日
Dim apstrShimeDayPA		'勤怠締日PA
Dim apintGetudoFlg		'月度ﾌﾗｸﾞ
Dim apintGetudoFlgPA	'月度ﾌﾗｸﾞPA

Dim apstrLastShime		'締F締年月
Dim apstrLastShimePA	'締F締年月PA
Dim apstrLastShime_Fr	'締F締日_From
Dim apstrLastShimePA_Fr	'締F締日PA_From
Dim apstrLastShime_To	'締F締日_To
Dim apstrLastShimePA_To	'締F締日PA_To

Dim apintSyoriFlg
Dim apintSyoriFlgPA
Dim apintSyoriResult
Dim apintSyoriResultPA

Dim aplngOwnerKigyoCD	'FCｵｰﾅｰ企業CD
Dim apintShimeJoken		'締単位条件(0:企業 1:直営/FC)
Dim apShimeTani

Dim apstrShimeYotei		'締対象年月


On Error Resume Next

	'DB接続
	If Not cfConnectDatabase() Then
		Call asEditError(99)
	Else
		'ﾒｲﾝ処理
		If afGetData_List() = True Then
			
			If Cint(apintSyoriFlg) <> 1 And Cint(apintSyoriFlgPA) <> 1 Then
			'処理が終了
				'html 表示
				Call asMakeHtml_List()
			End If
		End If
		
		'DB接続解除
		Call cfCloseDatabase()

	End If
%>

<%
Function afGetData_List()
'************************************************************************
'*  関数名　　: Function afGetData_List() 
'*  版数　　　: 001
'*  機能概要　: 検索結果部メイン処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'************************************************************************
Dim objBASP

On Error Resume Next

	afGetData_List = False

	'** 変数設定 **
	Set objBASP = Server.CreateObject("BASP21")
	aplngKigyoCd        = Trim(CStr(Session("wk_ComCD")))		'企業CD
	apstrShimeYotei     = Trim(CStr(Request("hidShimeM")))		'締対象月度
	aplngOwnerKigyoCD   = Trim(CStr(Request("selTenpo")))		'FCｵｰﾅｰ企業CD
	apintShimeJoken     = Trim(CStr(Request("hidrdoShime")))	'締単位(0:企業 1:直営/FC)
	If apintShimeJoken ="" Then
		apintShimeJoken = 0
	End If
	apstrTenpoNm	    = objBASP.Base64(Trim(CStr(Request("selTenpoNm"))), 5)		'店舗ﾃﾞｰﾀ
	Set objBASP = Nothing

	'ﾏｽﾀﾃﾞｰﾀ取得
	If Not afGetData() Then
		Exit Function
	End If
	
	If Request("hidPhase")="1" Then
	'ﾃﾞｰﾀ更新(締処理)
		If Request("chkSyain")="1" Then
			'社員締
			If Not afUpdate(0,apstrShimeYotei,apstrLastShime_Fr,apstrLastShime_To,Request("chkPA")) Then
				Exit Function
			End If
		End If
		If Request("chkPA")="1" Then
			'PA締
			If Not afUpdate(1,apstrShimeYotei,apstrLastShimePA_Fr,apstrLastShimePA_To,0) Then
				Exit Function
			End If
		End If
	Else
	'対象データ検索
	End If
	
	'勤怠締F取得
	If Not afGetShimeF() Then
		Exit Function
	End If


	afGetData_List = True

	
End Function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData() 
'*  版数　　　: 001
'*  機能概要　: マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql 
Dim xData()
Dim xCnt
Dim xSystemDate
	
	afGetData = False	'初期化

	xSql = "SELECT 日付切替時刻,締日,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD = " & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description & "【SQL】" & xSql, "Error","tbf080")
			Call asEditError(99)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Call asEditError(1)
			Exit Function
	End Select
	apstrShimeDay    = xData(1,0)		'締日
	apintGetudoFlg   = xData(2,0)		'月度ﾌﾗｸﾞ
	apstrShimeDayPA  = xData(3,0)		'締日PA
	apintGetudoFlgPA = xData(4,0)		'月度ﾌﾗｸﾞPA
	xSystemDate      = cfSetDatetime	'システム日付
	
	Call csGetTodayDate(xSystemDate,xData(0,0),apstrToday)						'当日度取得
	Call csGetGetudo(apstrToday,apstrShimeDay,apintGetudoFlg,apstrMonth)		'月度取得
	Call csGetGetudo(apstrToday,apstrShimeDayPA,apintGetudoFlgPA,apstrMonthPA)	'月度PA取得

	'締対象年月の開始日、終了日取得
    Call csGetGetudoDate(apstrShimeYotei,apstrShimeDay,apintGetudoFlg,apstrLastShime_Fr,apstrLastShime_To)			
	'締対象年月の開始日、終了日取得(パート/アルバイト)
    Call csGetGetudoDate(apstrShimeYotei,apstrShimeDayPA,apintGetudoFlgPA,apstrLastShimePA_Fr,apstrLastShimePA_To)	

	afGetData = True	'戻値ｾｯﾄ
			
End Function
%>

<%
Function afGetShimeF()
'************************************************************************
'*  関数名　　: Function afGetShimeF() 
'*  版数　　　: 001
'*  機能概要　: 締ファイル取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql 
Dim xData()
Dim xCnt
	
	afGetShimeF = False

	'値初期化
	apintSyoriFlg      = 0
	apintSyoriFlgPA    = 0
	apintSyoriResult   = 0
	apintSyoriResultPA = 0
	apstrLastShime     = ""
	apstrLastShimePA   = ""
	
	If apintShimeJoken = 0 Then
	'企業
		xSql = " SELECT 締年月度,締年月度PA,処理中ﾌﾗｸﾞ,処理中ﾌﾗｸﾞPA,結果CD,結果CDPA"
		xSql = xSql & " FROM B_勤怠締F"
		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "   AND 店舗CD = 0"
	Else
	'直営/FC
		xSql = " SELECT MIN(締年月度) ,MIN(締年月度PA),"
		xSql = xSql & " WK_最終締.処理中ﾌﾗｸﾞ,WK_最終締.処理中ﾌﾗｸﾞPA,"
		xSql = xSql & " WK_最終締.結果CD,WK_最終締.結果CDPA"
		xSql = xSql & " FROM (SELECT M_店舗.企業CD,M_店舗.店舗CD,"
		xSql = xSql & "              CASE WHEN IsNUll(B_勤怠締F.締年月度,'')>=IsNUll(WK_企業締.締年月度,'')"
		xSql = xSql & "                   THEN IsNUll(B_勤怠締F.締年月度,'')"
		xSql = xSql & "                   ELSE IsNUll(WK_企業締.締年月度,'') END 締年月度,"
		xSql = xSql & "              CASE WHEN IsNUll(B_勤怠締F.締年月度PA,'')>=IsNUll(WK_企業締.締年月度PA,'')"
		xSql = xSql & "                   THEN IsNUll(B_勤怠締F.締年月度PA,'')"
		xSql = xSql & "                   ELSE IsNUll(WK_企業締.締年月度PA,'') END 締年月度PA,"
		xSql = xSql & "              IsNUll(B_勤怠締F.処理中ﾌﾗｸﾞ,0) 処理中ﾌﾗｸﾞ,"
		xSql = xSql & "              IsNUll(B_勤怠締F.処理中ﾌﾗｸﾞPA,0) 処理中ﾌﾗｸﾞPA,"
		xSql = xSql & "              IsNUll(B_勤怠締F.結果CD,0) 結果CD,"
		xSql = xSql & "              IsNUll(B_勤怠締F.結果CDPA,0) 結果CDPA"
		xSql = xSql & "         FROM M_店舗"
		xSql = xSql & "    LEFT JOIN B_勤怠締F"
		xSql = xSql & "           ON M_店舗.企業CD=B_勤怠締F.企業CD"
		xSql = xSql & "          AND  M_店舗.店舗CD=B_勤怠締F.店舗CD"
		xSql = xSql & "    LEFT JOIN (SELECT * FROM B_勤怠締F"
		xSql = xSql & "                WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=0) WK_企業締"
		xSql = xSql & "           ON  M_店舗.企業CD=WK_企業締.企業CD"
		xSql = xSql & "        WHERE M_店舗.企業CD=" & aplngKigyoCd
		xSql = xSql & "          AND FCｵｰﾅｰ企業CD IN(" & aplngOwnerKigyoCD & ")"
		xSql = xSql & "      ) WK_最終締"
		xSql = xSql & " GROUP BY WK_最終締.処理中ﾌﾗｸﾞ,WK_最終締.処理中ﾌﾗｸﾞPA,"
		xSql = xSql & " WK_最終締.結果CD,WK_最終締.結果CDPA	"
	End If	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetShimeF(list.asp):" & err.Description & "【SQL】" & xSql, "Error","tbf080")
			Call asEditError(99)
			Exit Function
		Case SQL_SUCCESS
			apstrLastShime     = xData(0,0)	'締日
			apstrLastShimePA   = xData(1,0)	'締日PA	
			apintSyoriFlg      = xData(2,0)
			apintSyoriFlgPA    = xData(3,0)
			apintSyoriResult   = xData(4,0)
			apintSyoriResultPA = xData(5,0)
	End Select

	'------------------------------------------------------------------
	'-- 最終締日の取得(勤怠締Fにデータがない場合は、           --------
	'-- 勤怠 Or 応援から締日を判断　最旧データの1月度前を設定) --------
	'------------------------------------------------------------------
	'* 社員 *
	If (apstrLastShime="" Or isnull(apstrLastShime)) Then
		If Not afGetKintaiF(0) Then Exit Function
	End If
	'* PA *
	If (apstrLastShimePA="" Or isnull(apstrLastShimePA)) Then
		If Not afGetKintaiF(1) Then Exit Function
	End If
	
	afGetShimeF = True	'戻値ｾｯﾄ
			
End Function
%>

<%
Function afGetKintaiF(vShainKbn)
'************************************************************************
'*  関数名　　: Function afGetKintaiF() 
'*  版数　　　: 001
'*  機能概要　: 勤怠・応援データ取得
'*  引数　　　: vShainKbn :社員区分 (0:社員 1:PA)
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xData()
Dim xCnt
Dim xSql
Dim xWhere

	afGetKintaiF = False

	'取得条件を設定
	Select Case Cint(vShainKbn)
		Case 0
			xWhere = " AND M_社員.社員区分 = 0 "
		Case 1
			xWhere = " AND M_社員.社員区分 <> 0 "
	End Select

	xSql = "SELECT MIN(年月日)"
	xSql = xSql & " FROM (SELECT 年月日"
	xSql = xSql & "       FROM B_勤怠F"
	xSql = xSql & "       INNER JOIN M_社員"
	xSql = xSql & "               ON B_勤怠F.企業CD = M_社員.企業CD"
	xSql = xSql & "              AND B_勤怠F.社員CD = M_社員.社員CD"
	xSql = xSql & "       WHERE B_勤怠F.企業CD = " & aplngKigyoCd & xWhere
	xSql = xSql & "       UNION "
	xSql = xSql & "       SELECT 年月日"
	xSql = xSql & "       FROM B_応援F"
	xSql = xSql & "       INNER JOIN M_社員"
	xSql = xSql & "               ON B_応援F.企業CD = M_社員.企業CD"
	xSql = xSql & "              AND B_応援F.社員CD = M_社員.社員CD "
	xSql = xSql & "       WHERE B_応援F.企業CD = " & aplngKigyoCd & xWhere
	xSql = xSql & "      ) AS データ" 

	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetKintaiF(list.asp):" & err.Description & "【SQL】" & xSql, "Error","tbf080")
			Call asEditError(99)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Call asEditError(10)
			Exit Function
	End Select

	If IsNull(xData(0,0)) Then
		xData(0,0) = apstrMonth
	End If
	
	Select Case Cint(vShainKbn)
		Case 0
			Call csGetGetudo(xData(0,0),apstrShimeDay,apintGetudoFlg,apstrLastShime)		'月度取得
			apstrLastShime = Format(dateadd("m",-1,apstrLastShime),"yyyy/mm")
		Case 1
			Call csGetGetudo(xData(0,0),apstrShimeDayPA,apintGetudoFlgPA,apstrLastShimePA)	'月度PA取得
			apstrLastShimePA = Format(dateadd("m",-1,apstrLastShimePA),"yyyy/mm")
	End Select

	afGetKintaiF = True

End Function
%>

<%
Sub asMakeHtml_List()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_List() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'************************************************************************
'disabled , checked変数
Dim xShainDisabled		'社員ﾁｪｯｸﾎﾞｯｸｽdisabled
Dim xPADisabled			'PAﾁｪｯｸﾎﾞｯｸｽdisabled
Dim xBtnDisabled		'締実行ﾎﾞﾀﾝdisabled
Dim xShainChecked		'社員ﾁｪｯｸﾎﾞｯｸｽchecked
Dim xPAChecked			'PAﾁｪｯｸﾎﾞｯｸｽchecked
'ﾃｷｽﾄ設定変数
Dim xShainText			'社員表示ﾃｷｽﾄ
Dim xPAText				'PA表示ﾃｷｽﾄ
Dim xShainFontColor		'社員ﾌｫﾝﾄ色
Dim xPAFontColor		'PAﾌｫﾝﾄ色
Dim xShainBackClass		'社員背景色ｸﾗｽ名
Dim xPABackClass		'PA背景色ｸﾗｽ名
Dim xMessage			'上部表示ﾃｷｽﾄ


	'値初期化
	xMessage        = "　"
	
	'社員ﾃﾞｰﾀ初期値(基本)
	xShainText      = "「" & Left(apstrShimeYotei,4) & "年" & Right(apstrShimeYotei,2) & "月度」の締処理を行います"
	xShainFontColor = "black"
	xShainBackClass = "cell_field"
	xShainDisabled  = ""
	xShainChecked   = "checked"
	xBtnDisabled    = ""
	'社員データチェック
	If Cint(apintSyoriFlg) <> 1 Then
		Select Case Cint(apintSyoriResult)
			Case 10
				xShainText      = Left(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),2)  & _
								 "月度の締処理で勤怠情報にエラーがありました<br>締処理はキャンセルされました</marquee>"
				xShainFontColor = "red"
			Case 20
				xShainText      = Left(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),2)  & _
								 "月度の締処理で応援情報にエラーがありました<br>締処理はキャンセルされました</marquee>"
				xShainFontColor = "red"
			Case 30
				xShainText      = Left(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),2)  & _
								 "月度の締処理で勤怠エラー情報に<br>未確認データがありました<br>締処理はキャンセルされました</marquee>"
				xShainFontColor = "red"
			Case 99
				xShainText      = Left(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),2)  & _
								 "月度の締処理でエラーがありました<br>締処理はキャンセルされました</marquee>"
				xShainFontColor = "red"
		End Select
		If apstrToday <= apstrLastShime_To Then
		'締対象が当月分の場合
			xShainText      = "当月分以降の締めを行うことはできません"
			xShainFontColor = "red"
			xShainDisabled  = "disabled"
			xShainChecked   = ""
			xBtnDisabled    = "disabled"
		Else
			If apstrShimeYotei <= apstrLastShime Then
			'締対象がすでに締済みの場合
				xShainText      = "締済み"
				xShainFontColor = "white"
				xShainBackClass = "cell_Shime_End"
				xShainDisabled  = "disabled"
				xShainChecked   = ""
				xBtnDisabled    = "disabled"
			Else
				If apstrShimeYotei > Format(DateAdd("m",1,apstrLastShime),"yyyy/mm") Then
				'締対象月の前月度以前のデータが締められていない場合
					xShainText      = "「" & Left(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),2)  & "月度」を先に勤怠締を行ってください"
					xShainFontColor = "red"
					xShainDisabled  = "disabled"
					xShainChecked   = ""
					xBtnDisabled    = "disabled"
				End If
			End If
		End If
	End If

	'P/Aﾃﾞｰﾀ初期値(基本)	
	xPAText      = "「" & Left(apstrShimeYotei,4) & "年" & Right(apstrShimeYotei,2) & "月度」の締処理を行います"
	xPAFontColor = "black"
	xPABackClass = "cell_field"
	xPADisabled  = ""
	xPAChecked   = "checked"
	'P/Aデータチェック
	If Cint(apintSyoriFlgPA) <> 1 Then
		Select Case Cint(apintSyoriResultPA)
			Case 10
				xPAText      = Left(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),2)  & _
							  "月度の締処理で勤怠情報にエラーがありました<br>締処理はキャンセルされました</marquee>"
				xPAFontColor = "red"
			Case 20
				xPAText      = Left(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),2)  & _
							  "月度の締処理で応援情報にエラーがありました<br>締処理はキャンセルされました</marquee>"
				xPAFontColor = "red"
			Case 30
				xPAText      = Left(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),2)  & _
								 "月度の締処理で勤怠エラー情報に<br>未確認データがありました<br>締処理はキャンセルされました</marquee>"
				xPAFontColor = "red"
			Case 99
				xPAText      = Left(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),2)  & _
								 "月度の締処理でエラーがありました<br>締処理はキャンセルされました</marquee>"
				xPAFontColor = "red"
		End Select

		If apstrToday <= apstrLastShimePA_To Then
		'締対象が当月分以降の場合
			xPAText      = "当月分以降の締めを行うことはできません"
			xPAFontColor = "red"
			xPADisabled  = "disabled"
			xPAChecked   = ""
		Else
			If apstrShimeYotei <= apstrLastShimePA Then
			'締対象月がすでに締められている場合
				xPAText      = "締済み"
				xPAFontColor = "white"
				xPABackClass = "cell_Shime_End"
				xPADisabled  = "disabled"
				xPAChecked   = ""
			Else
				If apstrShimeYotei > Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm") Then
				'締対象月の前月度以前のデータが締められていない場合
					xPAText      = "「" & Left(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),2)  & "月度」を先に勤怠締を行ってください"
					xPAFontColor = "red"
					xPADisabled  = "disabled"
					xPAChecked   = ""
				Else
					xBtnDisabled=""
				End If
			End If
		End If
	End If
%>
<form name="frmShime" action="default.asp" target="_self" method="post">

	<table width="100%">
	<tr valign="middle">
		<td align="center">
		<font color="blue"><%=xMessage%></font>
		<table align="center" width="800px" class="tbl_radius tbl_shadow tbl_border">
	<%If apintShimeJoken = 1 Then
	'直営/FC%>
		<tr>
			<td nowrap width="100px" style="height:30px;" class="cell_header cell_left">企業(E)</td>
			<td nowrap width="*" class="cell_field cell_left" colspan="3">
				<%=apstrTenpoNm%>
			</td>
		</tr>
	<%End If%>
		<tr>
			<td nowrap width="100px" style="height:60px;" class="cell_header cell_left">社員</td>
			<td nowrap width="120px" class="cell_field cell_left">
				<%=Left(apstrLastShime_Fr,4)%>年<%=Mid(apstrLastShime_Fr,6,2)%>月<%=Right(apstrLastShime_Fr,2)%>日～<br>
				<%=Left(apstrLastShime_To,4)%>年<%=Mid(apstrLastShime_To,6,2)%>月<%=Right(apstrLastShime_To,2)%>日
			</td>
			<td nowrap width="*" class="<%=xShainBackClass%> cell_left">
				<font color="<%=xShainFontColor%>"><%=xShainText%></font>
			</td>
			<td nowrap width="40px" class="cell_field cell_center">
				<input type="checkbox" name="chkSyain" value="1" <%=xShainDisabled%> onclick="asSetShimeDis();" <%=xShainChecked%>>
			</td>
		</tr>
		<tr>
			<td nowrap width="100px" style="height:60px;" class="cell_header cell_left">パート・アルバイト</td>
			<td nowrap width="120px" class="cell_field cell_left">
				<%=Left(apstrLastShimePA_Fr,4)%>年<%=Mid(apstrLastShimePA_Fr,6,2)%>月<%=Right(apstrLastShimePA_Fr,2)%>日～<br>
				<%=Left(apstrLastShimePA_To,4)%>年<%=Mid(apstrLastShimePA_To,6,2)%>月<%=Right(apstrLastShimePA_To,2)%>日
			</td>
			<td nowrap width="*" class="<%=xPABackClass%> cell_left">
				<font color="<%=xPAFontColor%>"><%=xPAText%></font>
			</td>
			<td nowrap width="40px" class="cell_field cell_center">
				<input type="checkbox" name="chkPA" value="1"<%=xPADisabled%> onclick="asSetShimeDis();"  <%=xPAChecked%>>
			</td>
		</tr>
			<input type="hidden" name="hidPhase"	value="1">
			<input type="hidden" name="hidShimeM"	value="<%=apstrShimeYotei%>">
			<input type="hidden" name="hidrdoShime"	value="<%=apintShimeJoken%>">
			<input type="hidden" name="selTenpo"	value="<%=aplngOwnerKigyoCD%>">
			<input type="hidden" name="selTenpoNm"	value="<%=apstrTenpoNm%>">
		</table>
		</td>
	</tr>
	</table>

</form>
<script Language="JavaScript">
<!--
	asSetShimeDis();
//-->
</script>
<%
End Sub
%>

<%
Function afUpdate(vShainKbn,vShimeGetudo,vShimeDateFrom,vShimeDateTo,apFlg)
'************************************************************************
'*  関数名　　: Function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 締処理実行
'*  引数　　　: vShainKbn      :社員区分 (0:社員 1:PA)
'*  　　　　　: vShimeGetudo   :締対象年月
'*  　　　　　: vShimeDateFrom :締対象年月開始日
'*  　　　　　: vShimeDateFrom :締対象年月終了日
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xData()
Dim xCnt
Dim wshShell		'オブジェクト
Dim xCommand	
Dim xCreateDate
Dim xAddComm
Dim xCommandAdd
Dim xIdx

On Error Resume Next

	afUpdate = False

	'作成日時ｾｯﾄ
	xCreateDate = cfSetDatetime	
	
	If apintShimeJoken = 0 Then
	'企業
		xSql = "SELECT 企業CD FROM B_勤怠締F WHERE 企業CD= " & aplngKigyoCd & " AND 店舗CD=0"
		Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(err.number, "afUpdate(list.asp):" & err.Description & "【SQL】" & xSql, "Error","tbf080")
				Call asEditError(99)
				Exit Function
			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
				xSql = ""
				xSql = xSql & " INSERT INTO B_勤怠締F ("
				xSql = xSql & " 企業CD"
				xSql = xSql & ",店舗CD"
				xSql = xSql & ",締年月度"
				xSql = xSql & ",締年月度PA"
				xSql = xSql & ",処理中ﾌﾗｸﾞ"
				xSql = xSql & ",処理中ﾌﾗｸﾞPA"
				xSql = xSql & ",結果CD"
				xSql = xSql & ",結果CDPA"
				xSql = xSql & ",ﾕｰｻﾞID"
				xSql = xSql & ",更新日付"
				xSql = xSql & ") VALUES ("
				xSql = xSql & aplngKigyoCd
				xSql = xSql & ",0"
				xSql = xSql & ",''"
				xSql = xSql & ",''"
				xSql = xSql & ",(CASE WHEN " & vShainKbn & " = 1 THEN 0 ELSE 1 END)"
				xSql = xSql & ",(CASE WHEN " & vShainKbn & " = 0 THEN 0 ELSE 1 END)"
				xSql = xSql & ",0"
				xSql = xSql & ",0"
				xSql = xSql & ",'" & Session("LogonID") & "'"
				xSql = xSql & ",'" & cfSetDatetime & "'"
				xSql = xSql & ")"
			Case SQL_SUCCESS
				xSql = ""
				xSql = xSql & " UPDATE B_勤怠締F"
				xSql = xSql & " SET 処理中ﾌﾗｸﾞ = (CASE WHEN " & vShainKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 1 END)"
				xSql = xSql & "    ,処理中ﾌﾗｸﾞPA = (CASE WHEN " & vShainKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 1 END)"
				xSql = xSql & "    ,ﾕｰｻﾞID = '" & Session("LogonID") & "'"
				xSql = xSql & "    ,更新日付 = '" & cfSetDatetime & "'"
				xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
		End Select
	Else
	'直営/FC
		xSql = ""
		xSql = xSql & " INSERT INTO B_勤怠締F ("
		xSql = xSql & " 企業CD,店舗CD)"
		xSql = xSql & " SELECT M_店舗.企業CD,M_店舗.店舗CD"
		xSql = xSql & " FROM M_店舗"
		xSql = xSql & " LEFT JOIN (SELECT * FROM B_勤怠締F WHERE 企業CD=" & aplngKigyoCd & ") B_勤怠締"
		xSql = xSql & "        ON M_店舗.企業CD = B_勤怠締.企業CD"
		xSql = xSql & "       AND M_店舗.店舗CD = B_勤怠締.店舗CD"
		xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
		xSql = xSql & "   AND FCｵｰﾅｰ企業CD IN(" & aplngOwnerKigyoCD & ")"
		xSql = xSql & "   AND B_勤怠締.企業CD IS NULL"

		objConn.EXECUTE xSql
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afUpdate(list.asp):" & err.Description & "【SQL】" & xSql, "Error","tbf080")
			Call asEditError(99)
			Exit Function
		End If
		xSql = ""
		xSql = xSql & " UPDATE B_勤怠締F"
		xSql = xSql & " SET 処理中ﾌﾗｸﾞ = (CASE WHEN " & vShainKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 1 END)"
		xSql = xSql & "    ,処理中ﾌﾗｸﾞPA = (CASE WHEN " & vShainKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 1 END)"
		xSql = xSql & "    ,ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xSql = xSql & "    ,更新日付 ='" & cfSetDatetime & "'"
		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "   AND 店舗CD IN (SELECT 店舗CD FROM M_店舗"
		xSql = xSql & "                  WHERE 企業CD = "& aplngKigyoCd
		xSql = xSql & "                    AND FCｵｰﾅｰ企業CD IN(" & aplngOwnerKigyoCD & ")"
		xSql = xSql & "                 )"
	End If
	
	objConn.EXECUTE xSql
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afUpdate(list.asp):" & err.Description & "【SQL】" & xSql, "Error","tbf080")
		Call asEditError(99)
		Exit Function
	End If
	if apFlg="" then apFlg=0
	xCommand = Cstr(apFlg)
	xCommand = xCommand & RIGHT("00000000" & Cstr(aplngKigyoCd),8)
	xCommand = xCommand & Cstr(vShainKbn)
	xCommand = xCommand & Cstr(vShimeGetudo)
	xCommand = xCommand & Cstr(vShimeDateFrom)
	xCommand = xCommand & Cstr(vShimeDateTo)
	xCommand = xCommand & RIGHT("        " & Cstr(Session("LogonID")),8)
	xCommand = xCommand & ASPIT_TYPE
	xCommand = xCommand & Cstr(xCreateDate)
	xCommand = xCommand & LEFT(Cstr(vShainKbn) & Cstr(Session.SessionID) & "                     ",21)
	If apintShimeJoken = 1 Then
	'直営/FC
		For xIdx = 1 To Len(aplngOwnerKigyoCD)+1
			If Mid(aplngOwnerKigyoCD,xIdx,1) = "," Or xIdx = Len(aplngOwnerKigyoCD)+1 Then
				xCommandAdd = xCommandAdd & RIGHT("00000000" & Cstr(xAddComm),8) 
				If Mid(aplngOwnerKigyoCD,xIdx+2,1) <> "" Then
					xCommandAdd = xCommandAdd & ","
					xAddComm = ""
				End If
			Else
				If Mid(aplngOwnerKigyoCD,xIdx,1) <> " " Then
					xAddComm = xAddComm & Trim(Mid(aplngOwnerKigyoCD,xIdx,1))
				End If
			End If
		Next
	Else
		xCommandAdd = ""
	End If

	'勤怠締EXE実行
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "tbf080.exe " & xCommand & xCommandAdd

	Set wshShell=Nothing
	
	afUpdate = True

End Function
%> 
