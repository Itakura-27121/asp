<!-- Rev 12.12.19 meisai.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<% Response.Buffer = TRUE
'************************************************************************
'*  ファイル名	   : meisai.asp
'*  機能概要	   : 明細表示
'*  備考		   :
'*  更新履歴　　　 : Rev 12.12.19 新規作成 by 井上
'*	              : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************

'************************************************************************
' ■変数宣言 
'************************************************************************
'SESSION変数
Dim aplngLogonKigyoCd	'ﾛｸﾞｲﾝ企業CD
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apintFcMode         '(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrLogonUserId	'ﾛｸﾞｵﾝﾕｰｻﾞID
'検索引継項目
Dim apstrNyukinbi       '入金日
Dim apstrSelKigyoCd     '選択企業CD
Dim apstrSelTenpocsv    '選択店舗
Dim aparrSelTenpoCd()   '選択店舗CD
Dim apintShimeDay       '締日
Dim apintGatsudoFlag    '月度ﾌﾗｸﾞ

'画面明細出力用
Dim apstrMeisaiData()		'--- 明細表示用ﾃﾞｰﾀ
Dim apintMeisaiDataCnt		'--- 明細ﾃﾞｰﾀ件数
Dim apstrGetsudo            '--- 月度

Dim apStrPhase            'ボタンアクション
Const P_CON_SEARCH  = "SEARCH"


	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	call asMain
	
	'----------------------------------------------
	'　ﾃﾞｰﾀﾍﾞｰｽ接続解除
	'----------------------------------------------
	call cfCloseDatabase


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.12.19 新規作成 by 井上
'*           : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'----------------------------------------------
	'　セッション値の取得
	'----------------------------------------------
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	apstrSelKigyoCd   = Trim(CStr(cfNullToDefault(Request("selKigyo"),"")))
    apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	apstrNyukinbi     = Trim(CStr(cfNullToDefault(Request("selYear"),""))) & "/" & Trim(CStr(cfNullToDefault(Request("selMonth"),""))) & "/" & Trim(CStr(cfNullToDefault(Request("selDay"),"")))
	apstrSelTenpocsv  = Trim(CStr(cfNullToDefault(Request("sleTenpo"),"")))

    apintShimeDay     = CInt(cfNullToZero(Request("hidShimeDay")))
    apintGatsudoFlag  = CInt(cfNullToZero(Request("hidGatsudoFlag")))

	apstrGetsudo      = ""
	apStrPhase        = P_CON_SEARCH

	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	IF cfConnectDatabase = False Then Exit Sub
	
	'表示対象データの締状態のチェック
	if (afDispTenpoCheck = False) then
		Exit Sub
	end if	
	
	'表示対象データの取得
	if (afGetData = False) then
		Exit Sub
	end if

	'明細HTML文作成
	call asMakeMeisaiHTML
	
End Sub
%>

<%
Function afDispTenpoCheck()
'************************************************************************
'*  関数名　　: function afDispTenpoCheck() 
'*  機能概要　: 表示対象データの締状態のチェック
'*  引数　　　: 無し
'*  戻り値　　: 成功時:true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 12.12.19 新規作成  by 井上
'*           : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************
Dim xSql

	afDispTenpoCheck = False

	'対象の店舗数の取得
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "       WK_TBL.取得区分"
	xSql = xSql & "      ,WK_TBL.店舗数"
	xSql = xSql & "  FROM ( "
	xSql = xSql & "SELECT "
	xSql = xSql & "       0 AS 取得区分"
	xSql = xSql & "      ,count(M_店舗.店舗CD) AS 店舗数"
	xSql = xSql & "  FROM M_店舗 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrNyukinbi, apstrSelKigyoCd, apstrSelTenpocsv)
	xSql = xSql & "            ) WK_選択店舗"
	xSql = xSql & "    ON M_店舗.企業CD = WK_選択店舗.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
	'締状態による表示対象外の店舗数の取得
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT "
	xSql = xSql & "       1 AS 取得区分"
	xSql = xSql & "      ,count(M_店舗.店舗CD) AS 店舗数"
	xSql = xSql & "  FROM M_店舗 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrNyukinbi, apstrSelKigyoCd, apstrSelTenpocsv)
	xSql = xSql & "            ) WK_選択店舗"
	xSql = xSql & "    ON M_店舗.企業CD = WK_選択店舗.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
	xSql = xSql & " WHERE M_店舗.店舗CD NOT IN "
	xSql = xSql & "	        (SELECT 店舗CD"
	xSql = xSql & "	           FROM F_小口現金締F WITH(NOLOCK)"
	xSql = xSql & "           WHERE 1 = 1 "
	If apstrSelKigyoCd <> 0 Then
		xSql = xSql & "             AND 企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & "             AND 締年月日 >= '" & apstrNyukinbi & "'"
	xSql = xSql & "	        )"
	'締状態による表示対象の店舗数の取得
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT "
	xSql = xSql & "       2 AS 取得区分"
	xSql = xSql & "      ,count(M_店舗.店舗CD) AS 店舗数"
	xSql = xSql & "  FROM M_店舗 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrNyukinbi, apstrSelKigyoCd, apstrSelTenpocsv)
	xSql = xSql & "            ) WK_選択店舗"
	xSql = xSql & "    ON M_店舗.企業CD = WK_選択店舗.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
	xSql = xSql & " WHERE M_店舗.店舗CD IN "
	xSql = xSql & "	        (SELECT 店舗CD"
	xSql = xSql & "	           FROM F_小口現金締F WITH(NOLOCK)"
	xSql = xSql & "           WHERE 1 = 1 "
	If apstrSelKigyoCd <> 0 Then
		xSql = xSql & "             AND 企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & "             AND 締年月日 >= '" & apstrNyukinbi & "'"
	xSql = xSql & "	        )"
	xSql = xSql & "	      ) WK_TBL"
	xSql = xSql & "	ORDER BY WK_TBL.取得区分"

	xResult = cfMkArraySearchData(xSql,apintMeisaiDataCnt,apstrMeisaiData,False)
	Select Case xResult	
	Case SQL_NG, SQL_DATA_NONE
		Call csOutputLogTxt(err.number, "afDispTenpoCheck(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asDisplayMsg(99)
		Exit Function	
	End Select

	'表示対象店舗がない場合
	If cint(cfNullToZero(apstrMeisaiData(1, 0))) = 0 Then
		Call asDisplayMsg(4)
		Exit Function
	ElseIf cint(cfNullToZero(apstrMeisaiData(1, 1))) = 0 Then
		Call asDisplayMsg(6)
		Exit Function
	End If
	
	'締処理が行なわれた店舗がある場合
	If cint(cfNullToZero(apstrMeisaiData(1, 2))) <> 0 Then
		'月度を取得
		Call csGetGetudo(apstrNyukinbi, apintShimeDay ,apintGatsudoFlag, apstrGetsudo)
	End If

	afDispTenpoCheck = True
	
End Function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  機能概要　: 明細表示ﾃﾞｰﾀの取得
'*  引数　　　: 無し
'*  戻り値　　: 成功時:true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 12.12.19 新規作成  by 井上
'*           : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************
Dim xSql

	afGetData = False

	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "       M_店舗.企業CD"
	xSql = xSql & "      ,M_店舗.店舗CD"
	xSql = xSql & "      ,M_店舗.店舗名称"
	xSql = xSql & "      ,ISNULL(前回入金日TBL.前回入金日,0) AS 前回入金日"
	xSql = xSql & "      ,ISNULL(前回入金日TBL.前回入金額,'') AS 前回入金額"
	xSql = xSql & "      ,ISNULL(当月残高TBL.当月残高,0) + ISNULL(入金TBL.金額,0) - ISNULL(出金TBL.金額,0)"
	xSql = xSql & "      ,今回入金額TBL.金額 AS 今回入金額"
	xSql = xSql & "      ,M_企業.企業略称"	
	xSql = xSql & "  FROM M_店舗 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrNyukinbi, apstrSelKigyoCd, apstrSelTenpocsv)
	xSql = xSql & "            ) WK_選択店舗"
	xSql = xSql & "    ON M_店舗.企業CD = WK_選択店舗.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
	'前回入金日,前回入金額
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "    (SELECT "
	xSql = xSql & "            A.企業CD"
	xSql = xSql & "           ,A.店舗CD"
	xSql = xSql & "           ,MAX(A.年月日) AS 前回入金日"
	xSql = xSql & "           ,(SELECT 金額 FROM F_小口現金入金F B WITH(NOLOCK)"
	xSql = xSql & "              WHERE B.企業CD = A.企業CD"
	xSql = xSql & "                AND B.店舗CD = A.店舗CD"
	xSql = xSql & "                AND B.年月日 = MAX(A.年月日)) AS 前回入金額"
	xSql = xSql & "       FROM F_小口現金入金F A WITH(NOLOCK)"
	xSql = xSql & "      WHERE 1 = 1 "
	If apstrSelKigyoCd <> 0 Then
		xSql = xSql & "        AND 企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & "        AND 年月日 < '" & apstrNyukinbi & "'"
	xSql = xSql & "      GROUP BY 企業CD,店舗CD"
	xSql = xSql & "    ) 前回入金日TBL"
	xSql = xSql & "    ON M_店舗.企業CD = 前回入金日TBL.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = 前回入金日TBL.店舗CD"
	'現在残高
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "    (SELECT "
	xSql = xSql & "            A.企業CD"
	xSql = xSql & "           ,A.店舗CD"
	xSql = xSql & "           ,A.当月残高"
	xSql = xSql & "       FROM F_小口現金締F A WITH(NOLOCK)"
	xSql = xSql & "      WHERE 1 = 1 "
	If apstrSelKigyoCd <> 0 Then
		xSql = xSql & "        AND A.企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & "        AND A.締年月日 = ("
	xSql = xSql & "              SELECT MAX(B.締年月日) FROM F_小口現金締F B WITH(NOLOCK)"
	xSql = xSql & "               WHERE B.企業CD = A.企業CD AND B.店舗CD = A.店舗CD"
	xSql = xSql & "                         )"
	xSql = xSql & "    ) 当月残高TBL"
	xSql = xSql & "    ON M_店舗.企業CD = 当月残高TBL.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = 当月残高TBL.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "    (SELECT "
	xSql = xSql & "            A.企業CD"
	xSql = xSql & "           ,A.店舗CD"
	xSql = xSql & "           ,SUM(A.金額) AS 金額"
	xSql = xSql & "       FROM F_小口現金入金F A WITH(NOLOCK)"
	xSql = xSql & "      WHERE 1 = 1 "
	If apstrSelKigyoCd <> 0 Then
		xSql = xSql & "        AND A.企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & "        AND A.年月日 > ("
	xSql = xSql & "              SELECT ISNULL(MAX(B.締年月日),'0000/00/00') FROM F_小口現金締F B WITH(NOLOCK)"
	xSql = xSql & "               WHERE B.企業CD = A.企業CD AND B.店舗CD = A.店舗CD"
	xSql = xSql & "                         )"
	xSql = xSql & "        AND A.年月日 < '" & apstrNyukinbi & "'"
	xSql = xSql & "      GROUP BY A.企業CD,A.店舗CD"
	xSql = xSql & "    ) 入金TBL"
	xSql = xSql & "    ON M_店舗.企業CD = 入金TBL.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = 入金TBL.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "    (SELECT "
	xSql = xSql & "            A.企業CD"
	xSql = xSql & "           ,A.店舗CD"
	xSql = xSql & "           ,SUM(A.金額) AS 金額"
	xSql = xSql & "       FROM F_小口現金出金F A WITH(NOLOCK)"
	xSql = xSql & "      WHERE 1 = 1 "
	If apstrSelKigyoCd <> 0 Then
		xSql = xSql & "        AND A.企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & "        AND A.年月日 > ("
	xSql = xSql & "              SELECT ISNULL(MAX(B.締年月日),'0000/00/00') FROM F_小口現金締F B WITH(NOLOCK)"
	xSql = xSql & "               WHERE B.企業CD = A.企業CD AND B.店舗CD = A.店舗CD"
	xSql = xSql & "                         )"
	xSql = xSql & "        AND A.年月日 <= '" & apstrNyukinbi & "'"
	xSql = xSql & "      GROUP BY A.企業CD,A.店舗CD"
	xSql = xSql & "    ) 出金TBL"
	xSql = xSql & "    ON M_店舗.企業CD = 出金TBL.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = 出金TBL.店舗CD"
	'今回入金額
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "    (SELECT "
	xSql = xSql & "            企業CD"
	xSql = xSql & "           ,店舗CD"
	xSql = xSql & "           ,金額"
	xSql = xSql & "       FROM F_小口現金入金F WITH(NOLOCK)"
	xSql = xSql & "      WHERE 1 = 1 "
	If apstrSelKigyoCd <> 0 Then
		xSql = xSql & "        AND 企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & "        AND 年月日 = '" & apstrNyukinbi & "'"
	xSql = xSql & "    ) 今回入金額TBL"
	xSql = xSql & "    ON M_店舗.企業CD = 今回入金額TBL.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = 今回入金額TBL.店舗CD"
	'企業名
	xSql = xSql & " INNER JOIN M_企業 ON M_店舗.企業CD = M_企業.企業CD"
	'検索条件
	xSql = xSql & " WHERE 1 = 1 "
	If apstrSelKigyoCd <> 0 Then
		xSql = xSql & " AND M_店舗.企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & "   AND M_店舗.店舗CD NOT IN "
	xSql = xSql & "	   (SELECT 店舗CD"
	xSql = xSql & "	      FROM F_小口現金締F WITH(NOLOCK)"
	xSql = xSql & "      WHERE 1 = 1 "
	If apstrSelKigyoCd <> 0 Then
		xSql = xSql & "    AND 企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & "        AND 締年月日 >= '" & apstrNyukinbi & "'"
	xSql = xSql & "	   )"
	xSql = xSql & "	ORDER BY M_店舗.企業CD"
	xSql = xSql & "	        ,M_店舗.店舗CD"

	xResult = cfMkArraySearchData(xSql,apintMeisaiDataCnt,apstrMeisaiData,False)
	Select Case xResult	
	Case SQL_DATA_NONE
	'該当データ無し
		Call asDisplayMsg(4)
		Exit Function	
	Case SQL_NG
	'エラー時
		Call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asDisplayMsg(99)
		Exit Function	
	End Select

	afGetData = True
	
End Function
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.12.19 新規作成 by 井上
'*           : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************
	'/** 変数宣言 **/
	Dim xKigyoCode
	Dim xKigyoName
	Dim xCode
	Dim xName
	Dim xZenkaiDay
	Dim xZenkaiNyukin
	Dim xNyukinmae
	Dim xNyukinKonkai
	Dim xHidNyukinKonkai
	Dim xNyukingo
	Dim xDataIdx		'--- ﾃﾞｰﾀのｲﾝﾃﾞｯｸｽ
	Dim xSelKigyoCode
	Dim xCodeCsv

	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

%>
  <form name="frmMeisai" id="idFrmMeisai" action="default.asp" target="_self" method="POST" onsubmit="return false">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML() %>

<!-- 明細部 -->
	<br>
	<table class="tbl_radius" width="740px;">
	  <colgroup>
	    <col width="60px">
	    <col width="220px">
	    <col width="90px">
	    <col width="85px">
	    <col width="95px">
	    <col width="95px">
	    <col width="95px">
	  </colgroup>
	  <tr>
	    <td colspan="4"></td>
	    <td class="cell_header cell_center">一括入金</td>
	    <td class="cell_field"><input type="text" id="idtxtIkkatsu" name="txtIkkatsu" class="txt_100per" style="text-align: right;ime-mode: disabled;" maxlength="7"
	        onblur="csjHaneiChange(this);" value=""></td>
	    <td class="cell_center"><img src="<%= G_CON_IMG_BTN_SUB_HANEI %>" class="img_button" onclick="if (csjNyukinCheck(frmMeisai.txtIkkatsu,-1)==true){asjOnclickHanei();};" alt="反映"></td>
	  </tr>
	  <tr>
	    <td colspan="7">&nbsp;</td>
	  </tr>
	  <tr>
	    <td class="cell_header cell_center">店舗CD</td>
	    <td class="cell_header cell_center">店舗名</td>
	    <td class="cell_header cell_center">前回入金日</td>
	    <td class="cell_header cell_center">前回入金額</td>
	    <td class="cell_header cell_center">入金前残高</td>
	    <td class="cell_header cell_center">今回入金額</td>
	    <td class="cell_header cell_center">入金後残高</td>
	  </tr>
<%  
	xDataIdx = 0
	xCodeCsv = ""
	
	Do until xDataIdx > apintMeisaiDataCnt - 1
		
		'--- 企業CD
		xKigyoCode      = apstrMeisaiData(0, xDataIdx)
		'--- 店舗CD
		xCode           = cint(cfNullToZero(apstrMeisaiData(1, xDataIdx)))
		'--- 店舗名
		xName           = Trim(cstr(cfNullToDefault(apstrMeisaiData(2, xDataIdx),"")))
		'--- 前回入金日,前回入金額
		If Trim(cstr(cfNullToDefault(apstrMeisaiData(3, xDataIdx),""))) = "0" _
		  Or Trim(cstr(cfNullToDefault(apstrMeisaiData(3, xDataIdx),""))) = "" Then
			xZenkaiDay    = ""
			xZenkaiNyukin = ""
		Else
			xZenkaiDay    = Trim(cstr(cfNullToDefault(apstrMeisaiData(3, xDataIdx),"")))
			xZenkaiNyukin = FormatNumber(CCur(cfNullToDefault(apstrMeisaiData(4, xDataIdx),"")),0)
		End If
		'--- 入金前残高
		xNyukinmae         = FormatNumber(CCur(cfNullToZero(apstrMeisaiData(5, xDataIdx))), 0)
		xNyukinmaeNoFormat = CCur(cfNullToZero(apstrMeisaiData(5, xDataIdx)))
		'--- 今回入金額
		If Trim(CStr(cfNullToDefault(apstrMeisaiData(6, xDataIdx),""))) = "" Then
			xNyukinKonkai = ""
			xHidNyukinKonkai = 0
		Else
			xNyukinKonkai = CCur(cfNullToZero(apstrMeisaiData(6, xDataIdx)))
			xHidNyukinKonkai = CCur(cfNullToZero(apstrMeisaiData(6, xDataIdx)))
		End If
		'--- 入金後残高
		xNyukingo       = FormatNumber(CCur(cfNullToZero(apstrMeisaiData(5, xDataIdx)) + cfNullToZero(apstrMeisaiData(6, xDataIdx))), 0)

		If xDataIdx > 0 Then
			xKigyoName = apstrMeisaiData(7, xDataIdx - 1)
		End If

%>
	  <% If apintFcMode = 1 AND apstrMeisaiData(7, xDataIdx) <> xKigyoName Then %>
	  <tr>
	    <td class="cell_break_level1" colspan="7"><%= apstrMeisaiData(7, xDataIdx) %></td>
	  </tr>
	  <% End If %>
	  <tr id="divMeisai_<%= xDataIdx %>">
	    <td class="cell_field cell_right"><%= xCode %></td>
	    <td class="cell_field cell_left"><%= xName %></td>
	    <td class="cell_field cell_center"><%= xZenkaiDay %></td>
	    <td class="cell_field cell_right"><%= xZenkaiNyukin %></td>
	    <td class="cell_field cell_right"><%= xNyukinmae %></td>
	    <td class="cell_field cell_center"><input type="text" id="idtxtKonkai_<%=xDataIdx%>" name="txtKonkai" class="txt_100per" 
	        onblur="if (csjNyukinCheck(this,<%=xDataIdx%>)==true){asjSetKingaku(this,<%= xDataIdx %>);};" style="text-align: right;ime-mode: disabled;" maxlength="7" value="<%= xNyukinKonkai %>"></td>
	    <td class="cell_field cell_right"><label id="idlblNyukingo_<%= xDataIdx %>" name="lblNyukingo"><%= xNyukingo %></label></td>
		<input type="hidden" id="idhidKigyoCd_<%= xDataIdx %>"   name="hidKigyoCd_<%= xDataIdx %>"   value="<%= xKigyoCode %>">	    
		<input type="hidden" id="idhidTenpoCd_<%= xDataIdx %>"   name="hidTenpoCd_<%= xDataIdx %>"   value="<%= xCode%>">	    
		<input type="hidden" id="idhidNyukinmae_<%= xDataIdx %>" name="hidNyukinmae_<%= xDataIdx %>" value="<%= xNyukinmaeNoFormat%>">
		<input type="hidden" id="idhidNyukin_<%= xDataIdx %>"    name="hidNyukin_<%= xDataIdx %>"    value="<%= xHidNyukinKonkai%>">
		<input type="hidden" id="idhidNyukingo_<%= xDataIdx %>"  name="hidNyukingo"                  value="<%= xNyukingo%>">
	  </tr>
<%				

		xDataIdx = xDataIdx + 1
		If apstrSelKigyoCd <> 0	Then
			If xDataIdx = 1 Then
				xSelKigyoCode = xKigyoCode
				xCodeCsv = xCode
			Else
				xCodeCsv = xCodeCsv & "," & xCode
			End If
		Else
			If xDataIdx = 1 Then
				xSelKigyoCode = 0
				xCodeCsv = Right("0000000" & xKigyoCode,8) & Right("000" & xCode,4)
			Else
				xCodeCsv = xCodeCsv & "," & Right("0000000" & xKigyoCode,8) & Right("000" & xCode,4)
			End If
		End If
	Loop
%>

	</table>
	
<!-- 隠し項目作成 -->
	<input type="hidden" id="idhidPhase"              name="hidPhase"             value="<%= P_CON_PHASE_SEARCH%>">
	<!-- ■検索条件項目 -->
	<input type="hidden" id="idhidselMeisaiYear"      name="selMeisaiYear"        value="<%= Left(apstrNyukinbi,4) %>">
	<input type="hidden" id="idhidselMeisaiMonth"     name="selMeisaiMonth"       value="<%= Mid(apstrNyukinbi,6,2) %>">
	<input type="hidden" id="idhidselMeisaiDate"      name="selMeisaiDate"        value="<%= Right(apstrNyukinbi,2) %>">
	<input type="hidden" id="idhidselMeisaiTenpoList" name="selMeisaiTenpoList"   value="<%= apstrSelTenpocsv %>">
	<!-- ■更新処理用 -->
	<input type="hidden" id="idhidNyukinbi"           name="hidNyukinbi"          value="<%= apstrNyukinbi %>">
	<input type="hidden" id="idhidSelKigyoCd"         name="hidSelKigyoCd"        value="<%= xSelKigyoCode %>">
	<input type="hidden" id="idhidTenpoCdCsv"         name="hidTenpoCdCsv"        value="<%= xCodeCsv %>">
	<input type="hidden" id="idhidTenpoCnt"           name="hidTenpoCnt"          value="<%= xDataIdx %>">
	<%
	'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml()
    %>
  </form>

<%
End Sub 

Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 12.12.19 新規作成  by 井上
'************************************************************************	
	Dim xNyukinbi
	
	xNyukinbi = Trim(CStr(cfNullToDefault(Request("selYear"),""))) & "年"
	xNyukinbi = xNyukinbi & Trim(CStr(cfNullToDefault(Request("selMonth"),""))) & "月"
	xNyukinbi = xNyukinbi & Trim(CStr(cfNullToDefault(Request("selDay"),""))) & "日"
	xNyukinbi = xNyukinbi & "(" & WeekDayName(Weekday(apstrNyukinbi),True) & ")"

	%>
	
	<!-- ■検索条件表示部 -->
	<% If apstrGetsudo <> "" Then %>
	<div class="divMeisaiFrame" style="width:450px; height:auto;">
	<% Else %>
	<div class="divMeisaiFrame" style="width:300px; height:auto;">
	<% End If %>
		<table>
		<colgroup>
			<col width="55px" nowrap>
			<col width="45px" nowrap>
			<% If apstrGetsudo <> "" Then %>
			<col width="350px" nowrap>
			<% Else %>
			<col width="200px" nowrap>
			<% End If %>
		</colgroup>
		<tr>
			<td>入金日</td>
			<td>　：　</td>
			<td><%= xNyukinbi %></td>
		</tr>
		<% If apstrGetsudo <> "" Then %>
		<tr>
			<td colspan="3"><span class="forMessage">※<%= Left(apstrGetsudo,4) %>年<%= Right(apstrGetsudo,2) %>月度の締処理済みの店舗は表示されません。</span></td>
		</tr>		
		<% End If %>
		</table>
	</div>

<%
End Sub
%>