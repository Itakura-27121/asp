<!-- kensaku.asp Rev 23.11.17 -->
<%
'************************************************************************
'*	ファイル名　: kensaku.asp
'*  機能概要　　: 検索条件を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 11.6.24 新規作成 by 橋本
'*              : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./kensaku_js.asp"-->
<%
'変数宣言
Dim apIntDefault_ErrCd  'エラーコード
Dim apStrSysDate		'システム日付
Dim apLngKigyoCd		'所属企業コード
Dim apStrKessanD		'決算日
Dim apStrKessanM		'決算月
Dim apStrKitenDay       '基点日

Dim apIntIndex			'カウンタ
DIm apIntNendoFlg		'年度フラグ
Dim apIntGetudoFlg		'月度フラグ
Dim apStrNendo			'年
Dim apStrGetudo			'月度

Dim apIntKBN			'店舗区分
Dim apArrTenpoTbl()		'店舗保存配列
Dim apStrTenpoCnt		'店舗保存配列・件数

Dim apStrSelNendo       '検索条件(年)
Dim apStrSelMonth       '検索条件(月度)
Dim apStrRdoJyoken      '検索条件(ラジオボタン)
Dim apStrRdoJyokenName  '検索条件表示名
Dim apStrRdoTanni       '検索条件(検索単位：ラジオボタン)
Dim apStrSelTenpo       '検索条件(店舗)
Dim apStrSelTenpoName   '検索条件(店舗名)
Dim apStrSelTenpoIdx    '検索条件（店舗インデックス）
Dim apIntTransFlg       '遷移ボタンフラグ

Dim apStrCookieCount    'クッキーカウント
Dim apStrDispCount      '表示カウント
Dim apStrBackFlg        '戻るボタン押下フラグ
Dim apStrSeniMotoURL    '遷移元URL
Dim apStrKensakuOn      '検索/更新フラグ
Dim apStrBackUrl        '自画面URL

Dim apStrResetSelNendo  '年選択値(リセット用)
Dim apStrResetSelMonth  '月度選択値(リセット用)
Dim apStrResetRdoJyoken '検索条件選択値(リセット用)
Dim apIntResetTenpoIdx  '店舗選択インデックス値(リセット用)

Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: True : 成功,False : 失敗
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'************************************************************************
  Dim xStrSql			'SQL文字列
  Dim xIntKensu			'件数
  Dim xStrData()		'決算データ
	
  afGetHiduke = False
	
  'システム日付取得(yyyy/mm/dd)
  apStrSysDate=left(cfSetDatetime(),10)
	
  '決算月・決算日を抽出
  xStrSql = "SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
  xStrSql = xStrSql & " FROM M_企業"
  xStrSql = xStrSql & " WHERE 企業CD=" & apLngKigyoCd

  Select Case cfMkArraySearchData(xStrSql,xIntKensu,xStrData,False)
  Case SQL_NG
	apIntDefault_ErrCd = SQL_NG
	apStrDetail = "afGetHiduke(kensaku.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
	Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
	Exit Function
  Case SQL_DATA_NONE
	apIntDefault_ErrCd = 1
	Exit Function
  Case Else
  End Select

  '年度フラグ,月度フラグ
  apIntNendoFlg = xStrData(2,0)
  apIntGetudoFlg = xStrData(3,0)
	
  '月・日の累計期間を算出するときに比較する
  apStrKessanM = right("00" & Clng(xStrData(0,0)),2)
  apStrKessanD = right("00" & Clng(xStrData(1,0)),2)
	
  '月度を検索
  apStrGetudo = cfChangeNengetudo(apStrSysDate, apStrKessanM, apStrKessanD, apIntNendoFlg, apIntGetudoFlg)

  '年度を検索
  apStrNendo = Left(apStrSysDate,4)
	
  afGetHiduke = True

End Function

Function afGetHidukeFC()
'************************************************************************
'*  関数名　　	: afGetHidukeFC() 
'*  機能概要　	: 決算日取得(FCジー)
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功,False : 失敗
'*  備考　　　	: 
'*  更新履歴　	: 2011/08/25 新規作成 by 橋本
'************************************************************************
  Dim xStrSql           'SQL文字列
  Dim xIntKensu			'件数
  Dim xStrData()		'決算データ
	
  afGetHidukeFC = False
  
  'システム日付取得(yyyy/mm/dd)
  apStrSysDate=left(cfSetDatetime(),10)
  
  'SQL文作成
  xStrSql = "SELECT TOP(1) 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付"
  xStrSql = xStrSql & " FROM M_企業"
  xStrSql = xStrSql & " INNER JOIN"
  xStrSql = xStrSql & " (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD = " & Session("Wk_ComCd") & ") FC_店舗"
  xStrSql = xStrSql & " ON M_企業.企業CD = FC_店舗.企業CD"
  xStrSql = xStrSql & " LEFT JOIN M_企業修正"
  xStrSql = xStrSql & " ON M_企業.企業CD=M_企業修正.企業CD"
  xStrSql = xStrSql & " GROUP BY M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付"

  Select Case cfMkArraySearchData(xStrSql,xIntKensu,xStrData,False)
  Case SQL_NG
	apIntDefault_ErrCd = SQL_NG
	apStrDetail = "afGetHidukeFC(kensaku.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
	Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
	Exit Function
  Case SQL_DATA_NONE
	apIntDefault_ErrCd = 1
	Exit Function
  End Select

  '決算日を求める
  apStrKessanM   = Right("00" & xStrData(0,0),2)	'決算月
  apStrKessanD   = Right("00" & xStrData(1,0),2)	'決算日
  apIntNendoFlg  = Cint(xStrData(2,0))		'年度フラグ
  apIntGetudoFlg = Cint(xStrData(3,0))		'月度フラグ
  
  '月度を検索
  Call csGetGetudo(apStrSysDate,apStrKessanD,apIntGetudoFlg,apStrGetudo)

  '年度を検索
  apStrNendo = Left(apStrSysDate,4)
  
  afGetHidukeFC = True
	
End Function

Function afGetTenpo()
'************************************************************************
'*  関数名　　: Function afGetTenpo() 
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'************************************************************************
  Dim xStrSql		'SQL文
  Dim xTo
  Dim xArrData()
  Dim xIntDataCnt
  Dim xIntIdx
	
  afGetTenpo = False
	
  '閉店の基点日を取得
  Call csGetGetudoDate(Mid(apStrSysDate,1,7),apStrKessanD,apIntGetudoFlg,apStrKitenDay,xTo)

  '店舗一覧をワークに登録
  If Not cfCheckSelectBoxMaster(apIntKBN, apLngKigyoCd, Session("LOGONID"), False) Then
    apIntDefault_ErrCd = 2
    Exit Function	
  End If
	
  '---*---*---店舗取得(開始)---*---*---*---*---*---	
  If Session("PROCID") <> "TAF261" Then
  xStrSQL = "SELECT"
  xStrSQL = xStrSQL & " 表示順, 表示店舗CD"
  xStrSQL = xStrSQL & " FROM " & cfGetTargetMasterTableName(apIntKBN)
  xStrSQL = xStrSQL & " WHERE 表示企業CD=" & apLngKigyoCd
  xStrSQL = xStrSQL & " AND 表示店舗区分 = 0"
  xStrSQL = xStrSQL & " ORDER BY 表示順"
	
  Select Case cfMkArraySearchData(xStrSQL,apStrTenpoCnt,apArrTenpoTbl,False)
  Case SQL_NG
    Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)	
	apIntDefault_ErrCd = SQL_NG
	Exit Function
  Case SQL_DATA_NONE
    apIntDefault_ErrCd = 2
	Exit Function
  End Select
  End If
    
  '---*---*---店舗取得(終了)---*---*---*---*---*---	
	
  '閉店店舗チェック(ログイン店舗)
  If Session("Wk_ComType") = "4" Then
    xStrSql = ""
	xStrSql = xStrSql & "SELECT 企業CD, 店舗CD"
	xStrSql = xStrSql & "  FROM (" & cfGetSelectedTenpoSubQuery(0, apLngKigyoCd, Session("LOGONID"), 0, apStrKitenDay, apLngKigyoCd, cfGetLogonTenpoIndex(0,apLngKigyoCd,apIntTenpoCd,Session("LOGONID"),False))
	xStrSql = xStrSql & "       ) WK_選択店舗"

  Select Case cfMkArraySearchData(xStrSql, xIntDataCnt, xArrData, False)
    Case SQL_NG
      apIntDefault_ErrCd = 99
	  Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xStrSql, "Error", P_CON_LOG_NAME)
	  Exit Function
	Case SQL_DATA_NONE
	  apIntDefault_ErrCd = 8
	  Exit Function
	End Select
  End If
	
  afGetTenpo = True

End Function

Sub asSetSearchCondition()
'************************************************************************
'*  関数名      : Sub asSetSearchCondition() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.6.29 新規作成 by 橋本
'*              : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xArr
  Dim xStrSql		'SQL文
  Dim xArrData()
  Dim xIntDataCnt
  
  '遷移回数
  Call cfMoveCount(apStrCookieCount, apStrDispCount)
	
  '戻りフラグ
  If Request("hidBackflg") <> "" Then
    apStrBackFlg = Request("hidBackflg")
  Else
    apStrBackFlg = 0
  End If
	
  '検索/更新フラグ取得
  If Request("hidKensakuOn") <> "" then
    apStrKensakuOn = Request("hidKensakuOn")
  Else
    apStrKensakuOn = 0
  End If
  
  apStrNextSearchExecuteFlg = 0

  'Cookieより値取得
  Call cfGetCookieDdown(apStrBackFlg,apStrCookieCount,apStrDispCount,xArr)
  apIntTransFlg = 0
  
  If Request("hidDispCount") <> "" Then
    If apStrPhase <> P_CON_SEARCH And apStrPhase <> P_CON_UPDATE Then	
      '年
      If xArr("year") <> "" Then
        apStrSelNendo  = xArr("year")
      Else
        apStrSelNendo = xArr("selNendo")
      End If
    
      '月度
      If xArr("selMonth") <> "" Then
	    apStrSelMonth  = xArr("selMonth")
	  Else
	    apStrSelMonth  = Right(apStrGetudo,2)
	  End If
	  If Left(apStrSelMonth,1) = "0" Then
	    apStrSelMonth = Right(apStrSelMonth,1)
	  End If
		
      If apStrBackFlg = 0 Then
        '遷移リンク押下で当画面に遷移した場合
        apStrRdoJyoken =  Request("rdoJyoken")
        apStrRdoJyokenName = Request("hidRdoJyoKen")
        apStrRdoTanni = Request("rdoTanni")
        apStrSelTenpo = Request("selTenpoList")
        apIntGyotaiCd = Request("selGyotaiList")
        apStrGyotaiName = Request("hidSelGyotaiName")
        apStrSelTenpoIdx = Request("hidSelTenpoIdx")
        apIntTransFlg = 1
      Else
        '戻るボタン押下で当画面に遷移した場合
        apStrRdoJyoken = xArr("rdoJyoken")
        apStrRdoJyokenName = xArr("rdoJyokenName")
        apStrRdoTanni = xArr("rdoTanni")
        apStrSelTenpo = xArr("selTenpoList")
        apStrSelTenpoName = xArr("selTenpoName")
        apIntGyotaiCd = xArr("selGyotaiList")
        apStrGyotaiName = xArr("selGyotaiName")   
        apStrSelTenpoIdx = xArr("selTenpoList")   
      End If
      apStrNextSearchExecuteFlg = xArr("nextSearchExecuteFlg")

	Else
      '年度、月度、検索条件、店舗
      apStrSelNendo  = Request("selNendo")
	  apStrSelMonth  = Request("selMonth")
	  If apStrPhase = "" Then
        apStrRdoJyoken = "1"
      Else
        apStrRdoJyoken = Request("rdoJyoken")
      End If
	  apStrRdoJyokenName = Request("hidRdoJyoKen")
	  apStrSelTenpo = Request("selTenpoList")
	  apStrSelTenpoName = Request("hidSelTenpoName")
	  apIntGyotaiCd = Request("hidSelGyotaiCd")
      apStrGyotaiName = Request("hidSelGyotaiName")
	End If
  Else
    '年度、月度、検索条件、店舗
    apStrSelNendo  = Request("selNendo")
	apStrSelMonth  = Request("selMonth")
	If apStrPhase = "" Then
      apStrRdoJyoken = "1"
    Else
      apStrRdoJyoken = Request("rdoJyoken")
    End If
	apStrRdoJyokenName = Request("hidRdoJyoKen")
	apStrSelTenpo = Request("selTenpoList")
	apStrSelTenpoName = Request("hidSelTenpoName")	 
	apIntGyotaiCd = Request("hidSelGyotaiCd")
    apStrGyotaiName =Request("hidSelGyotaiName")
  End If
  
  '前画面からの遷移時
  If Cstr(apstrNextSearchExecuteFlg) = "1" Then
    '管理者ログイン時以外
    If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then
      '年度範囲チェック
      If Cint(apStrSelNendo) <> Cint(apStrNendo) And Cint(apStrSelNendo) <> Cint(apStrNendo) + 1 Then
        apIntDefault_ErrCd = 4
      End If
    End If    
  End If
  	  
  '戻り遷移先URL設定
  Call csSetBackURL(apStrKensakuOn, apStrBackFlg, xArr("hidSeniMot"), apStrBackURL ,apStrSeniMotoURL)
	
End Sub

Sub asMakeKensakuHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'************************************************************************
  '検索画面用Javascript作成
  Call asCreateKensakuJavascript
  
  Dim xIntIdx		'カウンタ
%>
<br>
<div id="divKensaku" class="divKensakuFrame" style="width:450px;height:auto;<% If apStrSearchFlg = "1" Then Response.Write "display:none" Else Response.Write "display:block" %>">
  <form id="frmSearch" name="frmSearch" method="post" action="">
    <table class="tbl_radius">
	  <colgroup>
	    <col width="100px">
		<col width="340px">
      </colgroup>
	  <tr>
	    <td nowrap class="common_search_cell_header">
		  対象年月
		</td>
		<td nowrap class="cell_field tbl_border">
		  <% '管理者ログイン時 %>
		  <% If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
		  <input type="text" id="idFromYear" name="selNendo" class="txtNum5" maxlength="4" onblur="afjChkNendo()" onfocus="this.focus()" value="<% If apStrSelNendo = "" Then Response.Write Left(apStrSysDate,4) Else Response.Write(apStrSelNendo) End If %>">
		  <input type="text" name="dummy" style="display:none">
		  <% Else %> 
		  <select id="idFromYear" name="selNendo" class="selNum5">
		    <% If apStrNendo <> "" Then
			     If apStrSelNendo = "" Then
			       apStrSelNendo = Left(apStrSysDate,4)
			     End If
			     For xIntIdx = Cint(apStrNendo) To Cint(apStrNendo) + 1
			       If Cint(apStrSelNendo) = xIntIdx Then %>
		    <option value='<%= xIntIdx %>' selected>
		        <% Else %>
			<option value='<%= xIntIdx %>'>
			    <% End If %>
			  <%= xIntIdx %></option>
			  <% Next
			   End If %>
		  </select>
		  <% End If %>&nbsp;年
		  <select id="selMonth" name="selMonth" class="selNum3">
		<% If apStrSelMonth = "" Then
		     apStrSelMonth = apStrGetudo
		   End If
		   For xIntIdx = 1 To 12
		     If xIntIdx = Cint(right(apStrSelMonth,2)) Then %>
		    <option value='<%= xIntIdx %>' selected><%=xIntIdx%></option>
		  <% Else %>
		    <option value='<%= xIntIdx %>'><%=xIntIdx%></option>
		  <% End If
		   Next %>
          </select>&nbsp;月度
		</td>
	  </tr>
	  <tr>
	    <td nowrap class="common_search_cell_header">
		  検索条件
		</td>
		<td nowrap class="cell_field tbl_border">
		  <input type="radio" id="rdoJyoKen1" name="rdoJyoken" value="1" <% If apStrRdoJyoken = "1" Then Response.Write "checked" End If %>>
          <label for="rdoJyoKen1">売上金額</label>
          <input type="radio" id="rdoJyoKen2" name="rdoJyoken" value="2" <% If apStrRdoJyoken = "2" Then Response.Write "checked" End If %>>
          <label for="rdoJyoKen2">客数</label>
		</td>
	  </tr>
	  <% If Session("PROCID") = "TAF261" Then %>
	  <tr>
	    <td class='common_search_cell_header'>企業名(R)</td>
		<td class='cell_field'>
		  <select id="idKigyoSelector" name="selKigyoList" class="sel_100per"></select>
		</td>
      </tr>
      <% End If %>
	  <% If Session("Wk_ComType") = "3" Then %>
	  <tr>
	    <td class="cell_header_search TenpoSearchAreaOpener">
		  店舗名
		  <img src="<%= G_CON_IMG_ICON_SEARCH_GLASS %>" id="imgTenpoSearch" 
		       class="img_button TenpoSearchAreaOpener" width="20px" height="20px">
		</td>
		<td nowrap class="cell_field tbl_border">
		  <select name="selTenpoList" id="idTenpoSelector" class="sel_100per">
		  </select>
		</td>
	  </tr>
	  <% End If %>
	  <tr>
	    <td>
		</td>
		<td class="cell_right">
		  <%'リセットボタン%>						
		  <img src="<%= G_CON_IMG_BTN_SUB_RESET%>" class="img_button" onclick="asjSearchReset();" alt="入力リセット" style="margin-top:5px;">
		</td>
	  </tr>
	</table>
	<input type="hidden" id="hidSearchDispFlg" name="hidSearchDispFlg" value="<%= apStrSearchFlg %>">
	<input type="hidden" id="hidPhase" name="hidPhase" value="<%= SESSION("PROCID") %>">
	<input type="hidden" name="hidKessanM" value="<%= apStrKessanM %>">
	<input type="hidden" name="hidKessanD" value="<%= apStrKessanD %>">
	<input type="hidden" name="hidNendoFlg" value="<%= apIntNendoFlg %>">
	<input type="hidden" name="hidGetudoFlg" value="<%= apIntGetudoFlg %>">
	<input type="hidden" id="hidTenpoCd" name="hidTenpoCd"　value="<%= apIntTenpoCd %>">
	<input type="hidden" id="hidSelTenpoCd" name="hidSelTenpoCd" value="<%= apStrSelTenpo%>">
	<input type="hidden" id="hidSelTenpoName" name="hidSelTenpoName" value="<%= Request("hidSelTenpoName") %>">
	<input type="hidden" id="hidSelKigyoName" name="hidSelKigyoName" value="<%= Request("hidSelKigyoName") %>">
	<% For xIntIdx=0 To apStrTenpoCnt-1
	    Response.Write("<input type='hidden' name='hidTenpoTbl' value=" & apArrTenpoTbl(0,xIntIdx) & ":" & apArrTenpoTbl(1,xIntIdx) & ">")
	   Next %>
	<input type="hidden" name="hidTenpoCnt" value="<%= apStrTenpoCnt %>">
	<input type="hidden" id="hidRdoJyoKen" name="hidRdoJyoKen" value="<%= Request("hidRdoJyoKen") %>">
	<input type="hidden" id="hidSelGyotaiCd"   name="hidSelGyotaiCd" value="<%= apIntGyotaiCd %>">
	<input type="hidden" id="hidSelGyotaiName" name="hidSelGyotaiName" value="<%= apStrGyotaiName %>">
	<input type="hidden" id="hidselNendo" name="hidselNendo" value="<%= Request("selNendo") %>">
	<input type="hidden" name="hidInputChk" value="0">
    <% 'リセット用hidden項目 %>
    <input type="hidden" id="hidResetTenpoIdx" name="hidResetTenpoIdx" value="<%= apIntResetTenpoIdx %>">
    <input type="hidden" id="hidResetRdoJyoken" name="hidResetRdoJyoken"   value="<%= apStrResetRdoJyoken %>">
    <input type="hidden" id="hidResetNendo" name="hidResetNendo"     value="<%= apStrResetSelNendo %>">
	<input type="hidden" id="hidResetMonth" name="hidResetMonth" value="<%= apStrResetSelMonth %>">
	<% '共通セレクト用hidden項目%>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apIntKBN %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Session("Wk_ComCd") %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LOGONID") %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apStrKitenDay%>">
	<% If apStrRdoTanni <> "2" And apStrSelTenpo <> "" And apStrPhase <> P_CON_UPDATE Then %>
      <input type="hidden" id="idSelect_Tenpo_InitValue"     name="Select_Tenpo_InitValue"    value="<%= apStrSelTenpo %>">
    <% Else %>
      <input type="hidden" id="idSelect_Tenpo_InitValue"     name="Select_Tenpo_InitValue"    value="<%= apStrSelTenpoIdx %>">
    <% End If %>
	<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
	<% If Session("PROCID") = "TAF261" Then %>
    <input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%= apLngKigyoCd %>">
	<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="0">
	<% End If %>
	<input type="hidden" id="idSelect_Common_FormId" name="Select_Common_FormId" value="frmSearch">
	<% 'ドリルダウン用hidden項目 %>
	<% Call csMoveDisp_hiddenHtml(apStrDispCount, apStrCookieCount, "0", P_CON_URL, apStrSeniMotoURL, apStrNextSearchExecuteFlg) %>
	<% 'セッションチェック用hidden項目
	   Call csSessionCheck_hiddenHtml() %>
  </form>
  <form id="frmChange" name="frmChange" action="default.asp" method="post">
	<input type="hidden" name="hidPhase" value="">
	<% 'セッションチェック用hidden項目
	   Call csSessionCheck_hiddenHtml() %>
  </form>
</div>
<br>
<%
End Sub
%>