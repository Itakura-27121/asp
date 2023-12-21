<!-- meisai.asp Rev 23.11.17 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名    : meisai.asp
'*  機能概要      : 
'*  備考          :
'*  更新履歴      : Rev 11.6.10 新規作成 by 橋本
'*                : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 村山
'*                : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
Dim apArrDataTbl()        'データ保存配列
Dim apArrMeisaiTbl()      'データ保存配列(明細)
Dim apIntDataCnt          '検索結果データ件数
Dim apIntGyotaiCd         '業態ｺｰﾄﾞ
Dim apIntTaisyoNendo      '対象年度
Dim apIntToujitu          '当年の祝祭日当日の曜日区分
Dim apIntTouZenjitu       '当年の祝祭日前日の曜日区分
Dim apIntZenToujitu       '前年の祝祭日当日の曜日区分
Dim apIntZenZenjitu       '前年の祝祭日前日の曜日区分
'Function afGetTenpoInfo()で取得
Dim aplngTenpoCd          '店舗CD
Dim apstrTenpoName        '店舗名称

Dim apstrHibetuLinkFlg	'日別予算入力へのリンク表示有無判断

Function afGetTenpoInfo()
'************************************************************************
'*  関数名      : Function afGetTenpoInfo() 
'*  機能概要    : 店舗CD、店舗名称の取得()
'*  引数        : 無し
'*  戻り値      : True:成功,False:失敗
'*  備考        :
'*  更新履歴    : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xSql
  Dim xTmpTbl()
  Dim xTmpCnt

  If apStrSelTenpoIdx = "" Then
    If apStrSelTenpo = "" Then
      apStrSelTenpoIdx = Request("hidSelTenpoIdx")
    Else
      apStrSelTenpoIdx = apStrSelTenpo
    End If
  End If

  afGetTenpoInfo = False

  xSql = ""
  xSql = xSql & "SELECT"
  xSql = xSql & " [M_店舗].[店舗CD]"
  xSql = xSql & " , [M_店舗].[店舗名称]"
  xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
  xSql = xSql & " WHERE EXISTS "
  xSql = xSql & "(SELECT * FROM "
  xSql = xSql & "("
  xSql = xSql & cfGetSelectedTenpoSubQuery(G_CON_FC_MODE_NORMAL, apLngKigyoCd, Session("LOGONID"), G_CON_TENPO_KBN_TENPO, apStrKitenDay, apLngKigyoCd, apStrSelTenpoIdx)
  xSql = xSql & ") AS WK_店舗"
  xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
  xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
  xSql = xSql & ")"
    
  Select Case cfMkArraySearchData(xSql, xTmpCnt, xTmpTbl, False)
  Case SQL_SUCCESS
    aplngTenpoCd   = CLng(xTmpTbl(0, 0))
    apstrTenpoName = CStr(xTmpTbl(1, 0))
  Case SQL_DATA_NONE
    'データ無しをエラーとする
    Call csOutputLogTxt(err.number, "afGetTenpoInfo(meisai.asp):SQL_DATA_NONE【SQL】" & xSql, "Error", Session("PROCID"))
    Exit Function
  Case Else
    'SQL_NG
    Call csOutputLogTxt(err.number, "afGetTenpoInfo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
    Exit Function
  End Select

  afGetTenpoInfo = True
    
End Function

Sub asGetInitData()
'************************************************************************
'*  関数名    : asGetInitData() 
'*  機能概要  : 初期処理
'*  引数      : 
'*  備考      :
'*  更新履歴  : Rev 11.6.10 新規作成 by 橋本
'*            : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************   
  Dim xStrYoubiNM   '曜日
  Dim xIntIdx
  Dim xStrMM     
  
  '初期値設定
  apIntToujitu = 1
  apIntTouZenjitu = 1
  apIntZenToujitu = 1
  apIntZenZenjitu = 1
  
  '業態コード(セレクトボックス値は企業CD+業態CD)
  If apStrBackFlg = 0 Then
    apStrSelGyotai = Request("hidSelGyotaiCd")
  End If
  apIntGyotaiCd = Right(apStrSelGyotai,4)

  '対象年度
  'apIntTaisyoNendo = Cint(Request("selNendo"))
  apIntTaisyoNendo = Cint(apStrSelNendo)
  
  '---*---*---画面遷移用(日別予算売上画面)の年取得---*---*---
  
  'システム日付取得(yyyy/mm/dd)
  apStrSysDate = Left(cfSetDatetime(),10)
  
  '年
  apIntYear = cfGetTaisyoNendo(apStrSelNendo & "/" & Mid(apStrSysDate,6,2),Request("hidKessanM"),Request("hidKessanD"),Request("hidNendoFlg"),Request("hidGetudoFlg"))
  
  '---*---*---明細テーブル作成---*---*---
  Erase apArrMeisaiTbl
  
  Redim apArrMeisaiTbl(7,7)
  
  xIntIdx = 0
  For xIntIdx = 0 To 6
    '曜日名取得
    Call afGetYoubiNM(Cint(xIntIdx)+1,xStrYoubiNM)
    '曜日区分
    apArrMeisaiTbl(0,xIntIdx) = Cint(xIntIdx)+1
    '曜日名
    apArrMeisaiTbl(1,xIntIdx) = xStrYoubiNM
    '前年平均売上
    apArrMeisaiTbl(2,xIntIdx) = "0"
    '前年構成比
    apArrMeisaiTbl(3,xIntIdx) = "0.00"
    '当年平均売上
    apArrMeisaiTbl(4,xIntIdx) = "0"
    '当年構成比
    apArrMeisaiTbl(5,xIntIdx) = "0.00"
    '前年祝前日の扱い
    apArrMeisaiTbl(6,xIntIdx) = "0"
    '当年祝前日の扱い
    apArrMeisaiTbl(7,xIntIdx) = "0"
  Next
  
  '---*---*---合計エリアのクリア---*---*---
  '曜日区分
  apArrMeisaiTbl(0,7) = "0"
  '曜日名(合計)
  apArrMeisaiTbl(1,7) = "合計"
  '前年平均売上
  apArrMeisaiTbl(2,7) = "0"
  '前年構成比
  apArrMeisaiTbl(3,7) = ""
  '当年平均売上
  apArrMeisaiTbl(4,7) = "0"
  '当年構成比
  apArrMeisaiTbl(5,7) = ""
  
End Sub

Function afGetM_Data()
'************************************************************************
'*  関数名   : afGetM_Data() 
'*  機能概要 : 明細データの取得（M_曜日別売上比率）
'*  引数     : 無し
'*  戻り値   : SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考     :
'*  更新履歴 : Rev 11.6.10 新規作成 by 橋本
'*           : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 村山
'*           : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xIntIdx             '添字
  Dim xIntIdy             '添字
  Dim xSql             'SQL文
  Dim xStrRadioValue  '検索条件（金額or客数）         
  
  '--*---*---ファイル検索--*---*---
  'SQL文作成
  If apStrRdoJyoken = "1" Then  
      xStrRadioValue = P_CON_KINGAKU
  Else
      xStrRadioValue = P_CON_KYAKUSU
  End if

  'エラー時も次のステップへ進む
  On Error Resume Next

  xSql = "SELECT 年度" 
  For xIntIdx = 1 To 7 Step 1
    xSql = xSql & ",曜日" & xStrRadioValue & xIntIdx & _
                  ",曜日" & xStrRadioValue & "比率" & xIntIdx
  Next
   
  xSql = xSql & " ,祝祭当日計算ﾌﾗｸﾞ,祝祭前日計算ﾌﾗｸﾞ"
  Select Case apStrRdoTanni
    Case "1" 
      xSql = xSql & " FROM M_曜日別売上比率" & _
                          " WHERE 企業CD = " & apLngKigyoCd & _
                          " AND 業態CD = " & apIntGyotaiCd & _
                          " AND (年度 = '" & apIntTaisyoNendo & "'" & _
                          " OR 年度 = '" & apIntTaisyoNendo-1 & "')"
    Case "2" 
      xSql = xSql & " FROM M_曜日別売上比率_店舗単位" & _
                          " WHERE 企業CD = " & apLngKigyoCd & _
                          " AND 店舗CD = " & aplngTenpoCd & _
                          " AND (年度 = '" & apIntTaisyoNendo & "'" & _
                          " OR 年度 = '" & apIntTaisyoNendo-1 & "')"
  End Select
  
  'データ取得
  afGetM_Data = cfMkArraySearchData(xSql,apIntDataCnt,apArrDataTbl,False)
  
  '--*---*---WK領域へデータ格納--*---*---
  Select Case afGetM_Data
  Case SQL_SUCCESS
    For xIntIdx = 0 To apIntDataCnt - 1 Step 1
      '前年データの場合
      If Clng(apArrDataTbl(0,xIntIdx)) = apIntTaisyoNendo-1 Then
        If apStrRdoJyoken = "1" Then  
          For xIntIdy = 0 To 6 Step 1 '金額
            '前年売上
            apArrMeisaiTbl(2,xIntIdy) = Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx))
            '前年売上構成比
            apArrMeisaiTbl(3,xIntIdy) = apArrDataTbl(2+2*xIntIdy,xIntIdx)
            '前年売上合計
            apArrMeisaiTbl(2,7) = Ccur(apArrMeisaiTbl(2,7)) + Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx))
          Next
        Else
          For xIntIdy = 0 To 6 Step 1 '客数
            '前年売上
            apArrMeisaiTbl(2,xIntIdy) = apArrDataTbl(1+2*xIntIdy,xIntIdx)
            '前年売上構成比
            apArrMeisaiTbl(3,xIntIdy) = apArrDataTbl(2+2*xIntIdy,xIntIdx)
            '前年売上合計
            apArrMeisaiTbl(2,7) = Ccur(apArrMeisaiTbl(2,7)) + Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx))
          Next
        End If
        apIntZenToujitu = apArrDataTbl(15,xIntIdx)  '祝祭日当日(前年)
        apIntZenZenjitu = apArrDataTbl(16,xIntIdx)    '祝祭日前日(前年)
      Else
        If apStrRdoJyoken = "1" Then  
          For xIntIdy = 0 To 6 Step 1 '金額
            '当年売上
            apArrMeisaiTbl(4,xIntIdy) = Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx))
            '当年売上構成比
            apArrMeisaiTbl(5,xIntIdy) = apArrDataTbl(2+2*xIntIdy,xIntIdx)
            '当年売上合計
            apArrMeisaiTbl(4,7) = Ccur(apArrMeisaiTbl(4,7)) + Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx))
          Next
        '当年データの場合
        Else
          For xIntIdy = 0 To 6 Step 1 '客数
            '当年売上
            apArrMeisaiTbl(4,xIntIdy) = Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx))
            '当年売上構成比
            apArrMeisaiTbl(5,xIntIdy) = apArrDataTbl(2+2*xIntIdy,xIntIdx)
            '当年売上合計
            apArrMeisaiTbl(4,7) = Ccur(apArrMeisaiTbl(4,7)) + Ccur(apArrDataTbl(1+2*xIntIdy,xIntIdx))
          Next
        End If
        apIntToujitu = apArrDataTbl(15,xIntIdx)     '祝祭日当日(当年)
        apIntTouZenjitu = apArrDataTbl(16,xIntIdx)    '祝祭日前日(当年)
      End If
    Next
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    apstrDetail = "afGetM_Data(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
    Call csOutputLogTxt(ERR.NUMBER, apstrDetail, "Error", P_CON_LOG_NAME)
  End Select

	'使用ユーザ判断チェック（2011/09/03 add by doi）
	If Not cfCheckUseFunction_t("TAF260", False) Then		'日別予算入力
		apstrHibetuLinkFlg = "1"
	Else
		apstrHibetuLinkFlg = "2"
	End if
    
    'taf264は廃止機能に(2022/07/07)

	'If Not cfCheckUseFunction_t("TAF264", False) Then		'日別予算入力(値引)
		'apstrHibetuLinkFlg = "1"
	'Else
		'apstrHibetuLinkFlg = "3"
	'End if
  
End Function

Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名   : Sub asMakeMeisaiHTML() 
'*  機能概要 : HTML文作成
'*  引数     : 無し
'*  備考     :
'*  更新履歴 : Rev 11.6.10 新規作成 by 橋本
'*           : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
'JavaScript文作成
Call asCreateMeisaiJavascript

If apStrRdoTanni = "2" Then
  apStrSelTenpoName = apstrTenpoName
End If

Dim xIntIdx       '添字
Dim xLngGoukei    '合計値
Dim xStrNM        '曜日名
%>
<div style="width:700px">
  <div class="divKensakuJyoken">
    <table>
      <tr>
        <td class="cell_left" width="220px">
          対象年度　： <% = apStrSelNendo %>年度
        </td>
        <% if apStrRdoTanni = "1" then %>
            <td class="cell_left" id="idGyotaiName" width="260px">
                業態名　： <%= apStrSelGyotaiName %>
            </td>
        <% else %>
            <td class="cell_left" id="idTenpoName" width="260px">
                店舗名　： <%= apStrSelTenpoName %>
            </td>
		<% end if %>
        <td class="cell_left" width="220px">
          検索条件　： <% = apStrRdoJyokenName %>
        </td>
      </tr>
    </table>
  </div>
  <br>
  <table width="100%">
    <tr>
      <td class="cell_left">
        <% if apstrHibetuLinkFlg = "1" then %>
        <% else %>
        <a href="javascript:asjLinkClick(<%=apstrHibetuLinkFlg%>);"><%= P_CON_LINK %></a>
        <% end if %>
      </td>
      <td class="cell_right">
        <img src="<%= G_CON_IMG_BTN_ZENNENCOPY %>" id="imgCopy" name="btnCopy" alt="前年情報を複写" class="img_button" onclick="afjCopy_LastData()">
      </td>
    </tr>
  </table>
  <form id="frmMeisai" name="frmMeisai" action="default.asp" method="post">
    <table id="tblMain" class="tbl_radius tbl_shadow tbl_border">
      <colgroup>
        <col width="100px">
        <col width="200px">
        <col width="150px">
        <col width="200px">
        <col width="150px">
      </colgroup>
      <tr>
        <td class="cell_header cell_center">
          曜日
        </td>
        <% If apStrRdoJyoken = "1" Then %>
        <td class="cell_header cell_center">
          前年平均売上金額
        </td>
        <td class="cell_header cell_center">
          構成比
        </td>
        <td class="cell_header cell_center">
          当年平均売上金額
        </td>
        <td class="cell_header cell_center">
          構成比
        </td>
        <% Else %>
        <td class="cell_header cell_center">
          前年平均客数
        </td>
        <td class="cell_header cell_center">
          構成比
        </td>
        <td class="cell_header cell_center">
          当年平均客数
        </td>
        <td class="cell_header cell_center">
          構成比
        </td>
        <% End If %>
      </tr>
      <% For xIntIdx = 0 To 6 Step 1 %>
      <tr>
        <td class="cell_field cell_center">
        <%= apArrMeisaiTbl(1,xIntIdx) %>
        </td>
        <td class="cell_field cell_right">
          <label id="idUriage_Last" name="idUriage_Last">
          <%= formatnumber(apArrMeisaiTbl(2,xIntIdx),0,-1,0,-1) %>
          </label>
          <input type="hidden" name="hidUriage_Last" value="<%= formatnumber(apArrMeisaiTbl(2,xIntIdx),0,-1,0,-1) %>">
        </td>
        <td class="cell_field cell_right">
          <label id="idKoseihi_Last" name="idKoseihi_Last">
          <%= formatnumber(apArrMeisaiTbl(3,xIntIdx),2,-1,0,0) %>%
        </label>
        <input type="hidden" id="hidKoseihi_Last" name="hidKoseihi_Last" value="<%= formatnumber(apArrMeisaiTbl(3,xIntIdx),2,-1,0,0) %>">
      </td>
      <td class="cell_field cell_right">
        <input type="text" id="txtUriage_This<%= xIntIdx %>" name="txtUriage_This"  maxlength="11" class="txt_100per txt_right" value="<%= formatnumber(apArrMeisaiTbl(4,xIntIdx),0,-1,0,-1) %>" onBlur="afjUriage_ThisProc(<%= xIntIdx %>)" onfocus="this.focus()">
      </td>
      <td class="cell_field cell_right">
        <label id="idKoseihi_This" name="idKoseihi_This">
        <%= formatnumber(apArrMeisaiTbl(5,xIntIdx),2,-1,0,0) %>%
        </label>
        <input type="hidden" id="hidKoseihi_This" name="hidKoseihi_This" value="<%= formatnumber(apArrMeisaiTbl(5,xIntIdx),2,-1,0,0) %>">
      </td>
    <% Next %>
    </tr>
    <tr>
      <td class="cell_header cell_center">合計</td>       
      <td class="cell_field cell_right">
        <label id="idSumUriage_Last">
        <%= formatnumber(apArrMeisaiTbl(2,7),0,-1,0,-1) %>
        </label>
      </td>
      <td class="cell_field cell_right" id="idSumKoseihi_Last">
      <%= Request("idSumKoseihi_Last") %>
      </td>
      <td class="cell_field cell_right">
        <label id="idSumUriage_This">
        <%= formatnumber(apArrMeisaiTbl(4,7),0,-1,0,-1) %>
        </label>
      </td>
      <td class="cell_field cell_right" id="idSumKoseihi_This">
      <%= Request("idSumKoseihi_This") %>
      </td>
    </tr>
    <tr>
      <td colspan="2" class="cell_header cell_left">
        前年の祝祭日当日の扱い
      </td>
      <td class="cell_field cell_left" id="txtZenToujitu">
      <% If Cstr(apIntZenToujitu) <> "" Then
           Call afGetYoubiNM(Cstr(apIntZenToujitu),xStrNM) %>
           <%= xStrNM %>
      <% End If %>
      </td>
      <td class="cell_header cell_left">
        当年の祝祭日当日の扱い
      </td>
      <td class="cell_field cell_left">
        <select id="selToujitu" name="selToujitu" style="width:70px">
        <% For xIntIdx= 1 To 7
             Call afGetYoubiNM(xIntIdx,xStrNM)
             If xIntIdx = Cint(apIntToujitu) Then %>
             <option value="<%= xIntIdx %>" selected><%= xStrNM %></option>
             <% Else %>
             <option value="<%= xIntIdx %>"><%= xStrNM %></option>
             <% End If %>
           <% Next %>
        </select>
      </td>
    </tr>
    <tr>
      <td colspan="2" class="cell_header cell_left">
        前年の祝祭日前日の扱い
      </td>
      <td class="cell_field cell_left" id="txtZenZenjitu">
      <% If Cstr(apIntZenZenjitu) <> "" Then
           Call afGetYoubiNM(Cstr(apIntZenZenjitu),xStrNM) %>
           <%= xStrNM %>
      <% End If %>
      </td>
      <td class="cell_header cell_left">
         当年の祝祭日前日の扱い
      </td>
      <td class="cell_field cell_left">
        <select id="selZenjitu" name="selZenjitu" style="width:70px">
        <% For xIntIdx= 1 To 7
             Call afGetYoubiNM(xIntIdx,xStrNM)
             If xIntIdx = Cint(apIntTouZenjitu) Then %>
             <option value="<%= xIntIdx %>" selected><%= xStrNM %></option>
          <% Else %>
             <option value="<%= xIntIdx %>"><%= xStrNM %></option>
          <% End If %>
        <% Next %>
        </select>
      </td>
    </tr>
    <input type="hidden" name="selNendo" value="<%= Request("selNendo") %>">
    <input type="hidden" name="selMonth" value="<%= Mid(apStrSysDate,6,2) %>">
    <input type="hidden" name="rdoJyoken" value="<%= apStrRdoJyoken %>">
    <input type="hidden" name="hidKessanM" value="<%= apStrKessanM %>">
    <input type="hidden" name="hidKessanD" value="<%= apStrKessanD %>">
    <input type="hidden" name="hidNendoFlg" value="<%= apIntNendoFlg %>">
    <input type="hidden" name="hidGetudoFlg" value="<%= apIntGetudoFlg %>">
    <input type="hidden" name="hidSelGyotaiCd" value="<%= apStrSelGyotai %>">
    <input type="hidden" name="hidSelGyotaiName" value="<%= Request("hidSelGyotaiName") %>">
    <input type="hidden" id="hidSelTenpoIdx" name="hidSelTenpoIdx" value="<%= apStrSelTenpo %>">
    <input type="hidden" name="hidSearchDispFlg" value="1">
    <input type="hidden" name="hidPhase" value="<%= P_CON_UPDATE %>">
    <input type="hidden" name="hidZenTou" value="<%= apIntZenToujitu %>">
    <input type="hidden" name="hidZenZen" value="<%= apIntZenZenjitu %>">
    <input type="hidden" name="hidIntYear" value="<%= apIntYear %>">
    <input type="hidden" id="idFcTenpoSelect_GyotaiInitialValue" value="<%= Request("hidSelGyotaiCd") %>">
    <input type="hidden" id="idFcTenpoSelect_FlagGyotaiNoSelect" value="0">
    <input type="hidden" name="hidInputChk" value="0">
    <% 'リセット用hidden項目 %>
    <input type="hidden" name="hidResetGyotaiCd" value="<%= apIntResetGyotaiCd %>">
    <input type="hidden" name="hidResetRdoJyoken"   value="<%= apStrResetRdoJyoken %>">
    <input type="hidden" name="hidResetNendo"     value="<%= apStrResetSelNendo %>">
    <% 'ドリルダウン用hidden項目 %>
    <% Call csMoveDisp_hiddenHtml(apStrDispCount, apStrCookieCount, "0", P_CON_URL, apStrSeniMotoURL, apStrNextSearchExecuteFlg) %>
    <% 'セッションチェック用hidden項目 %>
    <% Call csSessionCheck_hiddenHtml() %>
    </table>
  </form>
</div>
<%
End Sub

Function afDataTouroku()
'************************************************************************
'*  関数名    : afDataTouroku() 
'*  機能概要  : 明細データの登録/更新
'*  引数      : 無し
'*  戻り値    : 成功:true,失敗:false
'*  備考      :
'*  更新履歴  : Rev 11.6.10 新規作成 by 橋本
'*            : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xIntCnt       'データ件数
  Dim xCurUriage    '当月売上格納領域
  Dim xIntIdx       '添字
  Dim xSql       'SQL文
  Dim xStrJoken       '取得項目（金額or客数）         
  Dim xStrNOTJoken  '取得項目ではない項目（金額or客数）           
  Dim xCurKoseihi   '当月売上構成比
  
  afDataTouroku = False
  
  '--*---*---データ取得---*---*---
  xCurUriage = split(Request("txtUriage_This")," ")       '売上
  xCurKoseihi = split(Request("hidKoseihi_This"),",") '構成比
  apIntToujitu = Request("selToujitu")        '祝祭日当日
  apIntTouZenjitu = Request("selZenjitu")     '祝祭日前日
  
  '業態コード
  apIntGyotaiCd = Right(Request("hidSelGyotaiCd"),4)
  '対象年度
  apIntTaisyoNendo = Cint(Request("selNendo"))

  If Request("rdoJyoken") = "1" Then
    xStrJoken = P_CON_KINGAKU
    xStrNOTJoken = P_CON_KYAKUSU
  Else
    xStrJoken = P_CON_KYAKUSU
    xStrNOTJoken = P_CON_KINGAKU
  End If

  'DB接続
  If cfConnectDatabase = False Then
    apIntDefault_ErrCd = SQL_NG
    Exit Function
  End If
  
  'エラー時も次のステップへ進む
  On Error Resume Next
  
  'トランザクション
  objConn.BeginTrans
  
  '---------------------------------------------M_曜日別売上比率またはM_曜日別売上比率_店舗単位への登録更新処理
  '--*---*---データ検索---*---*---
  'SQL文作成
  Select Case apStrRdoTanni
    Case "1"
      xSql = "SELECT 企業CD FROM M_曜日別売上比率"
      xSql = xSql & " WHERE 企業CD = " & apLngKigyoCd
      xSql = xSql & " AND 業態CD = " & apIntGyotaiCd
    Case "2"
      xSql = "SELECT 企業CD FROM M_曜日別売上比率_店舗単位"
      xSql = xSql & " WHERE 企業CD = " & apLngKigyoCd
      xSql = xSql & " AND 店舗CD = " & aplngTenpoCd
  End Select
  xSql = xSql & " AND 年度 = " & apIntTaisyoNendo
      
  objRS.Open xSql,objConn
      
  If err<>0 Then
    'ロールバック
    objConn.RollbackTrans   
    apIntDefault_ErrCd = SQL_NG
    apstrDetail = "afDataTouroku(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
    Call csOutputLogTxt(ERR.NUMBER, apstrDetail, "Error", P_CON_LOG_NAME)
    Exit Function
  End If
  
  If objRS.eof Then
    '--*---*---登録処理---*---*---
    Select Case apStrRdoTanni
      Case "1"
        xSql = "INSERT INTO M_曜日別売上比率 (" & _
               "企業CD,業態CD,年度"
      Case "2"
        xSql = "INSERT INTO M_曜日別売上比率_店舗単位 (" & _
               "企業CD,店舗CD,年度"
    End Select
    For xIntIdx = 1 To 7 Step 1 
      xSql = xSql & ",曜日" & xStrJoken & Cstr(xIntIdx) & ",曜日" & xStrJoken & "比率" & Cstr(xIntIdx)
      xSql = xSql & ",曜日" & xStrNOTJoken & Cstr(xIntIdx) & ",曜日" & xStrNOTJoken & "比率" & Cstr(xIntIdx)
    Next
    xSql = xSql & ",祝祭当日計算ﾌﾗｸﾞ,祝祭前日計算ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付"
    xSql = xSql & ") VALUES ("
    xSql = xSql & Session("wk_ComCD") & ","
    Select Case apStrRdoTanni
      Case "1"
        xSql = xSql & apIntGyotaiCd & ","
      Case "2"
        xSql = xSql & aplngTenpoCd & ","
    End Select
    xSql = xSql & apIntTaisyoNendo 
    For xIntIdx = 0 To 6 Step 1
      xSql = xSql & "," & Ccur(trim(xCurUriage(xIntIdx))) 
      xSql = xSql & "," & Ccur(trim(xCurKoseihi(xIntIdx))) 
      xSql = xSql & ",0,0"
    Next
    xSql = xSql & "," & apIntToujitu
    xSql = xSql & "," & apIntTouZenjitu
    xSql = xSql & ",'" & Session("LogonID") & "'"
    xSql = xSql & ",'" & cfSetDateTime() & "')"
          
    objConn.EXECUTE xSql,xIntCnt
          
    If err<>0 Then
      'ロールバック
      objConn.RollbackTrans   
      apIntDefault_ErrCd = SQL_NG
      apstrDetail = "afDataTouroku(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
      Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,False)
      Call csOutputLogTxt(ERR.NUMBER, apstrDetail, "Error", P_CON_LOG_NAME)
      Exit Function
    Else
      Call csInsLog(1,xSql,xIntCnt,ERR.NUMBER,ERR.DESCRIPTION,False)
    End If
  Else
    '--*---*---更新処理---*---*---
    Select Case apStrRdoTanni
      Case "1"
        xSql = "UPDATE M_曜日別売上比率 SET "
      Case "2"
        xSql = "UPDATE M_曜日別売上比率_店舗単位 SET "
    End Select
    If Request("rdoJyoken") = "1" Then
      For xIntIdx = 1 To 7 Step 1 '金額 
        xSql = xSql & "曜日金額" & Cstr(xIntIdx) & "=" & Ccur(trim(xCurUriage(xIntIdx-1)))
        xSql = xSql & ",曜日金額比率" & Cstr(xIntIdx) & "=" & Ccur(trim(xCurKoseihi(xIntIdx-1))) & ","
      Next
    Else
      For xIntIdx = 1 To 7 Step 1 '客数 
        xSql = xSql & "曜日客数" & Cstr(xIntIdx) & "=" & Ccur(trim(xCurUriage(xIntIdx-1))) 
        xSql = xSql & ",曜日客数比率" & Cstr(xIntIdx) & "=" & Ccur(trim(xCurKoseihi(xIntIdx-1))) & ","
      Next
    End If
    xSql = xSql & "祝祭当日計算ﾌﾗｸﾞ = " & apIntToujitu & ","
    xSql = xSql & "祝祭前日計算ﾌﾗｸﾞ = " & apIntTouZenjitu & ","
    xSql = xSql & "ﾕｰｻﾞID = '" & Session("LogonID") & "',"
    xSql = xSql & "更新日付 = '" & cfSetDateTime() & "' "
    xSql = xSql & "WHERE 企業CD = " & apLngKigyoCd  
    Select Case apStrRdoTanni
      Case "1"
        xSql = xSql & " AND 業態CD = " & apIntGyotaiCd
      Case "2"
        xSql = xSql & " AND 店舗CD = " & aplngTenpoCd
    End Select
    xSql = xSql & " AND 年度 = " & apIntTaisyoNendo 
          
    objConn.EXECUTE xSql,xIntCnt
          
    If err<>0 Then
      'ロールバック
      objConn.RollbackTrans   
      apIntDefault_ErrCd = SQL_NG
      apstrDetail = "afDataTouroku(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
      Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,False)
      Call csOutputLogTxt(ERR.NUMBER, apstrDetail, "Error", P_CON_LOG_NAME)
      Exit Function
    Else
      Call csInsLog(1,xSql,xIntCnt,ERR.NUMBER,ERR.DESCRIPTION,False)
    End If
  End If
      
  'クローズ
  objRS.close
  
  'コミット
  objConn.CommitTrans 
  
  afDataTouroku = True
  
End Function

Function afGetYoubiNM(ByVal vYoubiCd,ByRef rYoubiNm)
'************************************************************************
'*  関数名    : afGetYoubiNM() 
'*  機能概要  : 曜日名作成
'*  引数      : vYoubiCd:曜日区分
'*  戻り値    : rYoubiNm:曜日名
'*  備考      :
'*  更新履歴  : Rev 11.6.10 新規作成 by 橋本
'************************************************************************
  Select Case vYoubiCd
  Case 1
      rYoubiNM = "日曜日"
  Case 2
      rYoubiNM = "月曜日"
  Case 3
      rYoubiNM = "火曜日"
  Case 4
      rYoubiNM = "水曜日"
  Case 5
      rYoubiNM = "木曜日"
  Case 6
      rYoubiNM = "金曜日"
  Case 7
      rYoubiNM = "土曜日"
  End Select
End Function
%>