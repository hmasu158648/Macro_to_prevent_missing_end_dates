Attribute VB_Name = "Module1"
Option Explicit

'============================================================
' 終了日時記入漏れ防止マクロ - メインモジュール
'============================================================
' 【このマクロの目的】
'   一覧シートで作業の開始日と終了日を管理し、
'   終了日の記入漏れを防止するためのシステムです。
'
' 【主な機能】
'   1. 未完了の作業がある場合、その作業を完了するまで他のシートへの移動を制限
'   2. 担当者が設定されているシートへのアクセス制御
'   3. ユーザー名を自動で取得して担当者チェック
'
'============================================================

'============================================================
' グローバル変数（プログラム全体で共有される変数）
'============================================================
' ※グローバル変数：どの関数からでも読み書きできる変数
Public g_LockRow As Long          '未完了作業の行番号（0の場合は未完了作業なし）
Public g_LockRowBValue As String  '未完了作業のシート名
Public g_UserName As String       'ログイン中のユーザー名
Public g_LastActiveSheet As String '1つ前にアクティブだったシート名
Public g_LastIchiranCell As String '一覧シートで最後に選択していたセル
Public g_LastSheetCell As String  '一覧以外のシートで最後に選択していたセル
Public g_MessageBranching As Boolean '内部処理用フラグ（メッセージ制御）
Public g_MessageAlreadyShown As Boolean '内部処理用フラグ（メッセージ制御）

'============================================================
' 定数定義（プログラム内で変更しない固定値）
'============================================================

' シート名の定数
Private Const SHEET_NAME_ICHIRAN As String = "一覧"

' 一覧シートの列を示す定数（列を文字で指定）
Private Const COL_NO As String = "B"          'B列：No/シート名
Private Const COL_TANTOUSHA As String = "C"   'C列：担当者
Private Const COL_KAISHI As String = "D"      'D列：開始日
Private Const COL_SHURYO As String = "E"      'E列：終了日

' データ開始行（1-2行目はヘッダー、3行目からデータ）
Private Const DATA_START_ROW As Long = 3

' D1セルで使用するキーワード（担当者情報の判定用）
Private Const KEYWORD_TANTOUSHA_PREFIX1 As String = "担当者："
Private Const KEYWORD_TANTOUSHA_PREFIX2 As String = "担当者:"
Private Const KEYWORD_TANTOUSHA_UNINPUT As String = "担当者名が未入力です"

'============================================================
' メイン処理関数
'============================================================

'============================================================
' 【一覧シートの未完了作業を探す】 UpdateLockInfo
'============================================================
' 機能:
'   一覧シートから現在のユーザーの未完了作業を探して、
'   グローバル変数に保存します
'
'
' 処理内容:
'   1. 一覧シートを開く
'   2. 3行目から最後の行まで1行ずつチェック
'   3. 以下の条件を満たす行を探す:
'      ・担当者（C列）が自分の名前
'      ・開始日（D列）が入力済み
'      ・終了日（E列）が空白
'   4. 見つかった行番号とシート名を保存
'
' 注意:
'   未完了作業が複数ある場合、最初の1つだけを対象にします
'============================================================
Public Sub UpdateLockInfo()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim tantousha As String
    Dim kaishiDate As Variant
    Dim shuryouDate As Variant
    
    '一覧シートを開く（エラーがあっても続ける）
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("一覧")
    On Error GoTo 0
    
    '一覧シートがない場合、リセットして終了
    If ws Is Nothing Then
        g_LockRow = 0
        g_LockRowBValue = ""
        Exit Sub
    End If
    
    '初期化：未完了作業なしの状態にする
    g_LockRow = 0
    g_LockRowBValue = ""
    
    'ユーザー名がまだ取得できていなければ取得する
    If g_UserName = "" Then
        g_UserName = GetUserNameFromRegistry()
    End If
    'ユーザー名が取得できない場合は終了
    If g_UserName = "" Then Exit Sub
    
    'データの最終行を調べる（B列を基準に）
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    'データが3行未満（ヘッダーだけ）の場合は終了
    If lastRow < 3 Then Exit Sub
    
    '未完了作業を探す（3行目から最終行まで）
    For i = 3 To lastRow
        '担当者名を取得して、空白を削除
        tantousha = ws.Cells(i, "C").Value
        tantousha = Replace(tantousha, " ", "")  '半角スペース削除
        tantousha = Replace(tantousha, "　", "")  '全角スペース削除
        
        '開始日と終了日を取得
        kaishiDate = ws.Cells(i, "D").Value
        shuryouDate = ws.Cells(i, "E").Value
        
        '条件チェック：自分の担当 AND 開始日あり AND 終了日なし
        If tantousha = g_UserName And kaishiDate <> "" And shuryouDate = "" Then
            '未完了作業を発見！
            g_LockRow = i                              '行番号を保存
            g_LockRowBValue = ws.Cells(i, "B").Value  'シート名を保存
            Exit For  '最初の1つだけを対象にする
        End If
    Next i
End Sub

'============================================================
' 【Office 365サインインユーザー名を取得】 GetUserNameFromRegistry
'============================================================
' 機能:
'   WindowsレジストリからOffice 365にサインインしているユーザーの表示名を取得し、
'   全ての空白文字を削除して返す
'
' 引数:
'   なし
'
' 戻り値:
'   Office 365ユーザー表示名（空白削除後）
'   取得に失敗した場合は空文字
'
' 処理の流れ:
'   1. TryGetOffice365DisplayName関数を呼び出してレジストリから表示名を取得
'   2. 取得成功時はRemoveAllSpaces関数で全ての空白を削除
'   3. 取得失敗時は空文字を返す
'
' 用途:
'   - 担当者名との比較に使用（空白の有無による誤判定を防ぐため空白削除）
'   - 未完了作業の検索時に現在のユーザーを特定
'
' 呼び出し元:
'   - UpdateLockInfo（未完了作業情報の更新時）
'   - Workbook_SheetActivate（シート移動時）
'   - Worksheet_SelectionChange（一覧シートでのセル選択時）
'
' 注意:
'   - Office 365にサインインしていない場合は空文字が返る
'   - エラーが発生しても処理を継続（On Error Resume Next）
'============================================================
Public Function GetUserNameFromRegistry() As String
    On Error Resume Next
    Dim userName As String
    
    'レジストリからOffice 365表示名を取得
    userName = TryGetOffice365DisplayName()
    
    '取得成功時は全ての空白を削除して返す
    If userName <> "" Then
        GetUserNameFromRegistry = RemoveAllSpaces(userName)
    Else
        '取得失敗時はメッセージを表示して空文字を返す
        MsgBox "Office 365のユーザー名を取得できませんでした。" & vbCrLf & vbCrLf & _
               "このマクロを使用するには、Office 365にサインインする必要があります。" & vbCrLf & _
               "サインイン後、ファイルを開き直してください。", _
               vbExclamation, "ユーザー名取得エラー"
        GetUserNameFromRegistry = ""
    End If
    On Error GoTo 0
End Function

'============================================================
' 【レジストリからOffice 365表示名を取得】 TryGetOffice365DisplayName
'============================================================
' 機能:
'   WindowsレジストリからOffice 365のユーザー表示名を取得
'
' 戻り値:
'   表示名（取得成功時）、空文字（取得失敗時）
'
' 注意:
'   これは内部的な処理で、Windowsのレジストリを読み取ります
'============================================================
Private Function TryGetOffice365DisplayName() As String
    'レジストリの定数定義
    Const HKEY_CURRENT_USER = &H80000001
    Const VALUE_NAME = "ConnectionUserDisplayName"
    
    Dim officeVersion As String
    Dim registryPath As String
    Dim registry As Object
    Dim identityKeys As Variant
    Dim serviceKeys As Variant
    Dim displayName As String
    Dim i As Long, j As Long
    
    'Officeバージョンを取得
    officeVersion = Application.Version ' 例: "16.0"
    registryPath = "Software\Microsoft\Office\" & officeVersion & "\Common\ServicesManagerCache\Identities"
    
    'WMIレジストリプロバイダーを取得
    Set registry = GetObject("winmgmts:\\.\root\default:StdRegProv")
    
    'レジストリのアイデンティティキーを列挙
    registry.EnumKey HKEY_CURRENT_USER, registryPath, identityKeys
    If IsNull(identityKeys) Then Exit Function
    
    '各アイデンティティをチェック
    For i = LBound(identityKeys) To UBound(identityKeys)
        'サービスキーを列挙
        registry.EnumKey HKEY_CURRENT_USER, _
                        registryPath & "\" & identityKeys(i), _
                        serviceKeys
        
        If Not IsNull(serviceKeys) Then
            '各サービスから表示名を取得
            For j = LBound(serviceKeys) To UBound(serviceKeys)
                registry.GetStringValue HKEY_CURRENT_USER, _
                    registryPath & "\" & identityKeys(i) & "\" & serviceKeys(j), _
                    VALUE_NAME, displayName
                
                '表示名が見つかったらすぐに返す
                If Not IsNull(displayName) And displayName <> "" Then
                    TryGetOffice365DisplayName = displayName
                    Exit Function
                End If
            Next j
        End If
    Next i
    
    '見つからなかった場合
    TryGetOffice365DisplayName = ""
End Function

'============================================================
' 【文字列から全ての空白を削除】 RemoveAllSpaces
'============================================================
' 機能:
'   文字列から半角スペースと全角スペースを全て削除
'
' 引数:
'   text - 空白削除対象の文字列
'
' 戻り値:
'   空白を全て削除した文字列
'
' 用途:
'   - ユーザー名や担当者名の比較時に空白による誤判定を防ぐ
'   - D1セルの値の整形
'============================================================
Private Function RemoveAllSpaces(ByVal text As String) As String
    text = Replace(text, " ", "")
    text = Replace(text, "　", "")
    RemoveAllSpaces = text
End Function

'============================================================
' ヘルパー関数（補助的な処理を行う関数）
'============================================================

'============================================================
' 【D1セルの値を取得】 GetCleanedD1Value
'============================================================
' 機能:
'   指定したシートのD1セルの値を取得し、空白を削除して返します
'
' 引数:
'   sheetName - シート名
'
' 戻り値:
'   D1セルの値（空白削除済み）
'============================================================
Public Function GetCleanedD1Value(ByVal sheetName As String) As String
    Dim ws As Worksheet
    Dim d1Value As String
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    
    If ws Is Nothing Then
        GetCleanedD1Value = ""
        Exit Function
    End If
    
    d1Value = ws.Range("D1").Value
    GetCleanedD1Value = RemoveAllSpaces(d1Value)
End Function

'============================================================
' 【担当者が未入力かチェック】 IsTantoushaUninput
'============================================================
' 機能:
'   D1セルに「担当者名が未入力です」という文字があるかチェック
'
' 戻り値:
'   True - 担当者未入力、False - 担当者が入力済み
'============================================================
Public Function IsTantoushaUninput(ByVal d1Value As String) As Boolean
    IsTantoushaUninput = (InStr(d1Value, KEYWORD_TANTOUSHA_UNINPUT) > 0)
End Function

'============================================================
' 【担当者情報があるかチェック】 HasTantoushaInfo
'============================================================
' 機能:
'   D1セルに「担当者：」または「担当者:」があるかチェック
'
' 戻り値:
'   True - 担当者が設定済み、False - 担当者未設定
'============================================================
Public Function HasTantoushaInfo(ByVal d1Value As String) As Boolean
    HasTantoushaInfo = (InStr(d1Value, KEYWORD_TANTOUSHA_PREFIX1) > 0 Or _
                        InStr(d1Value, KEYWORD_TANTOUSHA_PREFIX2) > 0)
End Function

'============================================================
' 【自分の名前が含まれるかチェック】 ContainsUserName
'============================================================
' 機能:
'   D1セルに指定したユーザー名が含まれているかチェック
'
' 戻り値:
'   True - 自分のシート、False - 他人のシート
'============================================================
Public Function ContainsUserName(ByVal d1Value As String, ByVal userName As String) As Boolean
    ContainsUserName = (InStr(d1Value, userName) > 0)
End Function

'============================================================
' 【担当者名を取り出す】 ExtractTantoushaName
'============================================================
' 機能:
'   D1セルの値から「担当者：」を削除して名前だけを取り出します
'
' 例:
'   "担当者：山田太郎" → "山田太郎"
'============================================================
Public Function ExtractTantoushaName(ByVal d1Value As String) As String
    Dim result As String
    result = d1Value
    result = Replace(result, KEYWORD_TANTOUSHA_PREFIX1, "")
    result = Replace(result, KEYWORD_TANTOUSHA_PREFIX2, "")
    ExtractTantoushaName = result
End Function

'============================================================
' 【一覧シートでシート名を探す】 FindSheetRowInIchiran
'============================================================
' 機能:
'   一覧シートのB列から指定したシート名を探して行番号を返します
'
' 戻り値:
'   行番号（見つかった場合）、0（見つからなかった場合）
'============================================================
Public Function FindSheetRowInIchiran(ByVal sheetName As String) As Long
    Dim ichiranWs As Worksheet
    Dim lastRow As Long
    Dim i As Long
    
    '一覧シートの取得を試行
    On Error Resume Next
    Set ichiranWs = ThisWorkbook.Worksheets(SHEET_NAME_ICHIRAN)
    On Error GoTo 0
    
    '一覧シートが存在しない場合は0を返して終了
    If ichiranWs Is Nothing Then
        FindSheetRowInIchiran = 0
        Exit Function
    End If
    
    'データ範囲の最終行を取得（B列基準）
    lastRow = ichiranWs.Cells(ichiranWs.Rows.Count, COL_NO).End(xlUp).Row
    
    '各行のB列（No列）をチェック
    For i = DATA_START_ROW To lastRow
        'シート名が一致する行を発見
        If ichiranWs.Cells(i, COL_NO).Value = sheetName Then
            FindSheetRowInIchiran = i
            Exit Function  '見つかったら即座に返す
        End If
    Next i
    
    '見つからなかった場合は0を返す
    FindSheetRowInIchiran = 0
End Function

'============================================================
' 【一覧シートの指定セルへ移動】 NavigateToIchiranCell
'============================================================
' 機能:
'   一覧シートを開いて、指定した行・列のセルを選択します
'
' 例:
'   NavigateToIchiranCell 10, "E" → 一覧シートの10行目E列へ移動
'============================================================
Public Sub NavigateToIchiranCell(ByVal rowNum As Long, ByVal colName As String)
    Dim ichiranWs As Worksheet
    
    '一覧シートの取得を試行
    On Error Resume Next
    Set ichiranWs = ThisWorkbook.Worksheets(SHEET_NAME_ICHIRAN)
    On Error GoTo 0
    
    '一覧シートが存在しない場合は終了
    If ichiranWs Is Nothing Then Exit Sub
    
    'イベントを一時的に無効化（無限ループ防止）
    Application.EnableEvents = False
    
    '一覧シートをアクティブにする
    ichiranWs.Activate

    '行番号が指定されている場合のみセルを選択
    If rowNum > 0 Then
        ichiranWs.Cells(rowNum, colName).Select
    End If
    
    'イベントを再有効化
    Application.EnableEvents = True
End Sub

'============================================================
' 【指定シートのセルへ移動】 NavigateToSheetCell
'============================================================
' 機能:
'   指定したシートを開いて、指定したセルを選択します
'
' 例:
'   NavigateToSheetCell "一覧", "A1" → 一覧シートのA1セルへ移動
'============================================================
Public Sub NavigateToSheetCell(ByVal sheetName As String, Optional ByVal cellAddress As String = "")
    Dim ws As Worksheet
    
    '指定されたシートの取得を試行
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    
    'シートが存在しない場合は終了
    If ws Is Nothing Then Exit Sub
    
    'イベントを一時的に無効化（無限ループ防止）
    Application.EnableEvents = False
    
    '指定されたシートをアクティブにする
    ws.Activate

    'セルアドレスが指定されている場合のみセルを選択
    If cellAddress <> "" Then
        ws.Range(cellAddress).Select
    End If
    
    'イベントを再有効化
    Application.EnableEvents = True
End Sub

'============================================================
' 【未完了作業の終了日欄へ移動】 NavigateToLockRowEndDate
'============================================================
' 機能:
'   一覧シートの未完了作業行のE列（終了日）へ移動します
'============================================================
Public Sub NavigateToLockRowEndDate()
    If g_LockRow > 0 Then
        NavigateToIchiranCell g_LockRow, COL_SHURYO
    End If
End Sub

