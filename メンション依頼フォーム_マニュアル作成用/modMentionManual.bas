Attribute VB_Name = "modMentionManual"
Option Explicit

' メンション依頼フォーム　依頼者向け操作マニュアル（改訂版2）
' Windows版PowerPoint用。日本語環境のVBE向けにCP932・CRLFで保存。
' 1. 空の .pptm で Alt+F11 → ファイル → ファイルのインポート からこの .bas を選ぶ。
' 2. Alt+F8 → CreateMentionManual を実行。新しい資料が開く。元の .pptm は開いたままにする。
' 3. 新しい資料で画像枠の外周を1つ選び、Alt+F8 → InsertManualPicture で画像を選ぶ。
'    一覧にない場合は、マクロの保存先を「開いているすべてのプレゼンテーション」にする。
'    強調枠は別の図形。切り取り範囲が見本と異なる場合は位置を調整する。
' 4. 作成した資料を .pptx で保存。マクロを再利用する場合は元の .pptm も保存する。
' 参照用のPDFや画像ファイルがなくても生成可能。自動保存・自動実行は行わない。

Private Const PAGE_COUNT As Long = 10
Private Const SLOT_TAG As String = "MENTION_MANUAL_SLOT"
Private Const JP_FONT As String = "Meiryo"

' 座標はポイント単位。色定数はVBAの &HBBGGRR 形式。
Private Const INK As Long = &H3F2328
Private Const BODY As Long = &H6A4F54
Private Const MUTED As Long = &H806D71
Private Const DIVIDER As Long = &HE9DDE0
Private Const PURPLE As Long = &HA94065
Private Const TEAL As Long = &H5B6714
Private Const ORANGE As Long = &H16419B
Private Const HIGHLIGHT As Long = &H3E63DC

Public Sub CreateMentionManual()
    Dim book As Presentation, pg As Slide
    Dim n As Long

    On Error GoTo Failed
    Set book = Application.Presentations.Add(msoTrue)
    With book.PageSetup
        .SlideWidth = 960
        .SlideHeight = 540
    End With

    ' リンク先のSlideIDを確定してから、各ページの内容を作成する。
    For n = 1 To PAGE_COUNT
        Set pg = book.Slides.Add(n, ppLayoutBlank)
        pg.Name = "MentionManual_" & Format$(n, "00")
        pg.DisplayMasterShapes = msoFalse
        pg.FollowMasterBackground = msoFalse
        With pg.Background.Fill
            .Solid
            .ForeColor.RGB = IIf(n = 1, RGB(243, 239, 250), vbWhite)
        End With
    Next n

    For n = 1 To PAGE_COUNT
        Set pg = book.Slides(n)
        Select Case n
            Case 1: DrawCover pg, book
            Case 2: DrawStart pg, book
            Case 3: DrawAttendance pg, book
            Case 4: DrawProxy pg, book
            Case 5: DrawDetails pg, book
            Case 6: DrawMultiple pg, book
            Case 7: DrawCancel pg, book
            Case 8: DrawSend pg, book
            Case 9: DrawValidation pg, book
            Case 10: DrawRetry pg, book
        End Select
    Next n
    book.Windows(1).View.GotoSlide 1
    Exit Sub
Failed:
    MsgBox "マニュアル作成中にエラーが発生しました。" & vbCrLf & Err.Description, vbExclamation
End Sub

' 画像は選択した枠にだけ埋め込む。キャンセルや読込エラーなら元の枠を残す。
Public Sub InsertManualPicture()
    Dim sel As Selection, slot As Shape, pic As Shape, pg As Slide
    Dim fileName As String, reason As String, moves As Long

    On Error GoTo Failed
    If Application.Windows.Count = 0 Then GoTo SelectFrame
    Set sel = Application.ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Then GoTo SelectFrame
    If sel.ShapeRange.Count <> 1 Then GoTo SelectFrame
    Set slot = sel.ShapeRange(1)
    If slot.Tags.Item(SLOT_TAG) <> "1" Then GoTo SelectFrame
    Set pg = slot.Parent

    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "画像を選択　" & slot.Name
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "画像", "*.png;*.jpg;*.jpeg;*.bmp"
        If .Show <> -1 Then Exit Sub
        fileName = .SelectedItems(1)
    End With

    Set pic = pg.Shapes.AddPicture(fileName, msoFalse, msoTrue, slot.Left, slot.Top, -1, -1)
    pic.LockAspectRatio = msoTrue
    If pic.Width / pic.Height > slot.Width / slot.Height Then
        pic.Width = slot.Width
    Else
        pic.Height = slot.Height
    End If
    pic.Left = slot.Left + (slot.Width - pic.Width) / 2
    pic.Top = slot.Top + (slot.Height - pic.Height) / 2
    pic.AlternativeText = slot.AlternativeText

    ' 強調枠や矢印を隠さないよう、画像を元の枠のすぐ上へ移動する。
    moves = pic.ZOrderPosition - slot.ZOrderPosition - 1
    Do While moves > 0
        pic.ZOrder msoSendBackward
        moves = moves - 1
    Loop
    slot.Delete
    Exit Sub
SelectFrame:
    MsgBox "このマニュアルの画像枠を1つ選択してください。", vbInformation
    Exit Sub
Failed:
    reason = Err.Description
    On Error Resume Next
    If Not pic Is Nothing Then pic.Delete
    On Error GoTo 0
    MsgBox "画像を挿入できませんでした。" & vbCrLf & reason, vbExclamation
End Sub

Private Sub StyleText(ByVal sh As Shape, ByVal caption As String, ByVal pt As Single, _
                      ByVal colorValue As Long, ByVal strong As Boolean, _
                      ByVal alignment As PpParagraphAlignment, ByVal face As String)
    With sh.TextFrame
        .AutoSize = ppAutoSizeNone
        .WordWrap = msoFalse
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        With .TextRange
            .Text = caption
            With .Font
                .Name = face
                .NameFarEast = JP_FONT
                .Size = pt
                .Bold = IIf(strong, msoTrue, msoFalse)
                .Color.RGB = colorValue
            End With
            With .ParagraphFormat
                .Bullet.Visible = msoFalse
                .Alignment = alignment
                .SpaceBefore = 0
                .SpaceAfter = 0
                .LineRuleWithin = msoTrue
                .SpaceWithin = 1
            End With
        End With
    End With
End Sub

Private Sub PutText(ByVal pg As Slide, ByVal caption As String, ByVal x As Single, ByVal y As Single, _
                    ByVal w As Single, ByVal h As Single, ByVal pt As Single, _
                    Optional ByVal colorValue As Long = BODY, Optional ByVal strong As Boolean = False, _
                    Optional ByVal alignment As PpParagraphAlignment = ppAlignLeft, _
                    Optional ByVal face As String = JP_FONT)
    Dim sh As Shape
    Set sh = pg.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, w, h)
    sh.Fill.Visible = msoFalse
    sh.Line.Visible = msoFalse
    StyleText sh, caption, pt, colorValue, strong, alignment, face
End Sub

Private Function SolidShape(ByVal pg As Slide, ByVal kind As MsoAutoShapeType, _
                            ByVal x As Single, ByVal y As Single, ByVal w As Single, _
                            ByVal h As Single, ByVal colorValue As Long) As Shape
    Dim sh As Shape
    Set sh = pg.Shapes.AddShape(kind, x, y, w, h)
    sh.Fill.Solid
    sh.Fill.ForeColor.RGB = colorValue
    sh.Line.Visible = msoFalse
    sh.Shadow.Visible = msoFalse
    Set SolidShape = sh
End Function

Private Sub Bar(ByVal pg As Slide, ByVal x As Single, ByVal y As Single, _
                ByVal w As Single, ByVal h As Single, ByVal colorValue As Long)
    Dim sh As Shape
    Set sh = SolidShape(pg, msoShapeRectangle, x, y, w, h, colorValue)
End Sub

Private Sub Rule(ByVal pg As Slide, ByVal x As Single, ByVal y As Single, _
                 ByVal dx As Single, ByVal dy As Single, Optional ByVal colorValue As Long = DIVIDER, _
                 Optional ByVal thickness As Single = 1)
    Dim sh As Shape
    Set sh = pg.Shapes.AddLine(x, y, x + dx, y + dy)
    sh.Line.ForeColor.RGB = colorValue
    sh.Line.Weight = thickness
End Sub

Private Sub StepNumber(ByVal pg As Slide, ByVal n As Long, ByVal x As Single, ByVal y As Single)
    Dim sh As Shape
    Set sh = SolidShape(pg, msoShapeOval, x, y, 27.36, 27.36, PURPLE)
    StyleText sh, CStr(n), 13, vbWhite, True, ppAlignCenter, "Arial"
End Sub

Private Sub ArrowRight(ByVal pg As Slide, ByVal x As Single, ByVal y As Single, _
                       ByVal w As Single, ByVal h As Single)
    Dim sh As Shape
    Set sh = SolidShape(pg, msoShapeRightArrow, x, y, w, h, PURPLE)
End Sub

Private Sub PhotoSlot(ByVal pg As Slide, ByVal caption As String, ByVal x As Single, _
                      ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                      ByVal pt As Single, Optional ByVal insetLeft As Single = 0, _
                      Optional ByVal insetTop As Single = 0)
    Dim sh As Shape
    Set sh = SolidShape(pg, msoShapeRectangle, x, y, w, h, RGB(248, 246, 253))
    sh.Name = "画像枠 " & caption
    sh.Tags.Add SLOT_TAG, "1"
    sh.AlternativeText = caption
    With sh.Line
        .Visible = msoTrue
        .ForeColor.RGB = RGB(154, 136, 192)
        .Weight = 1
        .DashStyle = msoLineDash
    End With
    StyleText sh, caption, pt, PURPLE, True, ppAlignCenter, JP_FONT
    sh.TextFrame.MarginLeft = insetLeft
    sh.TextFrame.MarginTop = insetTop
End Sub

Private Sub MarkBox(ByVal pg As Slide, ByVal x As Single, ByVal y As Single, _
                    ByVal w As Single, ByVal h As Single, Optional ByVal stroke As Long = HIGHLIGHT)
    Dim sh As Shape
    Set sh = pg.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
    sh.Fill.Visible = msoFalse
    sh.Shadow.Visible = msoFalse
    sh.Adjustments.Item(1) = 4.32 / h
    sh.Line.Visible = msoTrue
    sh.Line.Weight = 2.25
    sh.Line.ForeColor.RGB = stroke
End Sub

Private Sub BottomNote(ByVal pg As Slide, ByVal caption As String, ByVal y As Single, _
                       ByVal pt As Single, Optional ByVal caution As Boolean = False)
    Dim accent As Long, bg As Long, fg As Long
    If caution Then
        accent = ORANGE
        bg = RGB(255, 241, 228)
        fg = ORANGE
    Else
        accent = PURPLE
        bg = RGB(243, 239, 251)
        fg = RGB(76, 53, 118)
    End If
    Bar pg, 46.8, y, 866.16, 46.08, bg
    Bar pg, 46.8, y, 4.68, 46.08, accent
    PutText pg, caption, 65.52, y + 0.36, 837.36, 44.64, pt, fg, True
End Sub

Private Sub SpeakerNotes(ByVal pg As Slide, ByVal message As String)
    Dim sh As Shape
    For Each sh In pg.NotesPage.Shapes
        If sh.Type = msoPlaceholder Then
            If sh.PlaceholderFormat.Type = ppPlaceholderBody Then
                sh.TextFrame.TextRange.Text = message
                Exit Sub
            End If
        End If
    Next sh
End Sub

' 目次と各ページの共通ナビゲーション
Private Sub JumpArea(ByVal pg As Slide, ByVal dest As Slide, ByVal x As Single, _
                     ByVal y As Single, ByVal w As Single, ByVal h As Single)
    Dim sh As Shape
    Set sh = SolidShape(pg, msoShapeRectangle, x, y, w, h, vbWhite)
    sh.Name = "移動先 " & dest.Name
    sh.Fill.Transparency = 1
    With sh.ActionSettings(ppMouseClick)
        .Action = ppActionHyperlink
        .Hyperlink.Address = vbNullString
        .Hyperlink.SubAddress = CStr(dest.SlideID) & "," & CStr(dest.SlideIndex) & "," & dest.Name
    End With
End Sub

Private Sub MenuItem(ByVal pg As Slide, ByVal dest As Slide, ByVal caption As String, _
                     ByVal x As Single, ByVal w As Single, ByVal currentSection As Boolean)
    If currentSection Then
        PutText pg, caption, x, 12.24, w, 23.76, 11.6, PURPLE, True, ppAlignCenter
        Bar pg, x + 4.32, 43.7, w - 8.64, 3.24, PURPLE
    Else
        PutText pg, caption, x, 12.24, w, 23.76, 11.6, MUTED, False, ppAlignCenter
        JumpArea pg, dest, x, 6.48, w, 36.72
    End If
End Sub

Private Sub PageHeader(ByVal pg As Slide, ByVal book As Presentation, ByVal heading As String)
    Dim n As Long
    n = pg.SlideIndex
    PutText pg, "メンション依頼フォーム", 46.8, 13.68, 302.4, 21.6, 12, INK, True
    Rule pg, 46.8, 46.08, 866.16, 0
    MenuItem pg, book.Slides(2), "基本の入力", 466.56, 102.24, (n < 6)
    MenuItem pg, book.Slides(6), "複数の依頼", 586.8, 102.24, (n = 6 Or n = 7)
    MenuItem pg, book.Slides(8), "送信", 707.04, 68.4, (n = 8)
    MenuItem pg, book.Slides(9), "困ったとき", 794.16, 118.8, (n >= 9)
    PutText pg, heading, 44.64, 57.1, 871.2, 48.96, 30, INK, True
    Rule pg, 46.8, 504.36, 866.16, 0
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, PURPLE, True
    JumpArea pg, book.Slides(1), 43.2, 504.72, 68.4, 30.96
    PutText pg, "画面はフォームをもとに再現した例です。氏名・組織名は架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED
    PutText pg, Format$(n, "00") & "   /   " & CStr(PAGE_COUNT), 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight, "Arial"
End Sub

Private Sub ContentsItem(ByVal pg As Slide, ByVal dest As Slide, ByVal caption As String, _
                         ByVal x As Single, ByVal w As Single)
    Rule pg, x, 453.6, w, 0, RGB(201, 187, 228), 1.5
    PutText pg, "P." & Format$(dest.SlideIndex, "00"), x, 469.44, 44.64, 30.24, 14.5, PURPLE, True, ppAlignLeft, "Arial"
    PutText pg, caption, x + 46.8, 468, w - 38.16, 33.84, 17.2, INK, True
    JumpArea pg, dest, x, 449.28, w, 66.24
End Sub

' 以下はページごとの本文・画像枠。PhotoSlot の引数は枠名、左、上、幅、高さ、文字サイズの順。
Private Sub DrawCover(ByVal pg As Slide, ByVal book As Presentation)
    Dim panel As Shape
    Bar pg, 0, 0, 960, 7.2, PURPLE
    PutText pg, "依頼者向け　操作マニュアル", 51.84, 30.24, 576, 30.24, 16, PURPLE, True
    PutText pg, "メンション依頼フォーム", 46.8, 67.68, 873.36, 69.12, 43, INK, True
    PutText pg, "組織とCA名の入力から、送信完了の確認まで", 53.28, 143.28, 864, 32.4, 18.5
    Set panel = SolidShape(pg, msoShapeRectangle, 49.68, 202.32, 861.12, 209.52, vbWhite)
    panel.Line.Visible = msoTrue
    panel.Line.ForeColor.RGB = DIVIDER
    panel.Line.Weight = 0.7
    With panel.Shadow
        .Visible = msoTrue
        .ForeColor.RGB = RGB(57, 38, 95)
        .OffsetX = 0
        .OffsetY = 3
        .Blur = 10
        .Transparency = 0.88
    End With
    PhotoSlot pg, "フォーム全体（依頼者 XU123456）", 61.2, 215.06, 838.08, 184.38, 18
    PutText pg, "画面は再現例です。氏名・組織名は架空です。", 51.12, 418.32, 858.24, 20.88, 10.2, MUTED, False, ppAlignRight
    ContentsItem pg, book.Slides(2), "基本の入力", 52.56, 196.56
    ContentsItem pg, book.Slides(6), "複数の依頼", 276.48, 196.56
    ContentsItem pg, book.Slides(8), "送信と確認", 498.96, 196.56
    ContentsItem pg, book.Slides(9), "困ったとき", 714.24, 192.96
    SpeakerNotes pg, "スライドショーでは表紙の各項目をクリックすると、該当するページに移動できます。" & _
        "画面例はメンション依頼フォームのHTA・CSS・JavaScriptを使ってブラウザー上で再現しました。Windowsの表示環境により、文字やボタンの見え方が異なることがあります。"
End Sub

Private Sub DrawStart(ByVal pg As Slide, ByVal book As Presentation)
    PageHeader pg, book, "フォームを開いて、組織とCA名を入力する"
    StepNumber pg, 1, 48.96, 131.04
    PutText pg, "自分の拠点のフォルダを開く", 87.12, 128.16, 501.84, 33.12, 20, INK, True
    PutText pg, "「メンション依頼フォーム.hta」をダブルクリックします。", 84.96, 166.32, 820.8, 32.4, 17.3
    Rule pg, 48.24, 215.28, 863.28, 0
    StepNumber pg, 2, 48.96, 241.2
    PutText pg, "拠点と依頼者を確認する", 87.12, 238.32, 352.08, 33.12, 18.6, INK, True
    PutText pg, "画面左下の「拠点」と「依頼者」が、", 87.12, 280.08, 397.44, 28.08, 15.4
    PutText pg, "自分の情報と一致するか確認します。", 87.12, 308.16, 397.44, 28.08, 15.4
    Bar pg, 486, 249.84, 421.2, 49.29, DIVIDER
    PhotoSlot pg, "拠点・依頼者（XU123456）", 487.44, 251.28, 418.32, 46.41, 14
    Rule pg, 48.24, 355.68, 863.28, 0
    StepNumber pg, 3, 48.96, 379.44
    PutText pg, "Canvasからコピーする", 87.12, 376.56, 375.84, 33.12, 18.6, INK, True
    PutText pg, "対象の「組織」と「CA名」をコピーし、", 87.12, 418.32, 386.64, 28.08, 15.8
    PutText pg, "依頼1の各欄に貼り付けます。", 87.12, 446.4, 386.64, 28.08, 15.8
    Bar pg, 486, 374.4, 421.2, 106.28, DIVIDER
    PhotoSlot pg, "組織・CA名", 487.44, 375.84, 418.32, 103.4, 15
    SpeakerNotes pg, "画面下部の拠点と依頼者は自動で表示されます。この例では、拠点は「東京」、依頼者は「XU123456」です。"
End Sub

Private Sub DrawAttendance(ByVal pg As Slide, ByVal book As Presentation)
    PageHeader pg, book, "CAの出社状況に合わせて入力する"
    PutText pg, "出社", 48.24, 123.84, 410.4, 33.12, 21, PURPLE, True
    PutText pg, "公休・時短（時間外）", 498.96, 123.84, 410.4, 33.12, 21, PURPLE, True
    Bar pg, 46.8, 169.92, 414, 145.88, DIVIDER
    PhotoSlot pg, "出社・CA＋Gメンション", 48.24, 171.36, 411.12, 143, 15
    Bar pg, 497.52, 169.92, 414, 145.88, DIVIDER
    PhotoSlot pg, "公休・代理CA名・代理＋Gメンション", 498.96, 171.36, 411.12, 143, 14, 0, 35
    MarkBox pg, 52.13, 199.34, 63.73, 31.09
    MarkBox pg, 502.85, 236.64, 64.5, 31.09
    MarkBox pg, 627.97, 196.23, 132.12, 38.08
    Rule pg, 478.8, 128.16, 0, 286.56, DIVIDER, 1.1
    PutText pg, "「出社」を選びます。", 50.4, 336.24, 414, 29.88, 16.5
    PutText pg, "代理CA名の欄はグレーになり、", 50.4, 366.12, 414, 29.88, 16.5
    PutText pg, "入力は不要です。", 50.4, 396, 414, 29.88, 16.5
    PutText pg, "該当する出社状況を選び、", 499.68, 336.24, 416.88, 29.88, 16.2
    PutText pg, "「代理CA名」に個人名を1人ずつ入力します。", 499.68, 366.12, 416.88, 29.88, 16.2
    PutText pg, "代理CAが不明な場合は次のページへ。", 499.68, 396, 416.88, 29.88, 16.2
    BottomNote pg, "グループにも通知する場合は、「CA＋Gメンション」または「代理＋Gメンション」にチェックします。", 446.4, 14.5
    SpeakerNotes pg, "画面例では、グループにもメンションする場合を示しています。" & _
        "グループへの通知が不要な場合はチェックを入れません。出社状況を変更したら、オプションとタイプの選択を見直します。"
End Sub

Private Sub DrawProxy(ByVal pg As Slide, ByVal book As Presentation)
    PageHeader pg, book, "代理CAが不明な場合と、4人以上いる場合"
    PutText pg, "名前が不明、または記載を省くとき", 48.96, 123.12, 497.52, 33.12, 19.8, PURPLE, True
    PutText pg, "「代理CA記載なし」にチェックします。", 49.68, 167.76, 491.04, 28.08, 16
    PutText pg, "代理CA名の欄は空欄のまま進めます。", 49.68, 195.84, 491.04, 28.08, 16
    Bar pg, 48.24, 241.2, 457.2, 160.9, DIVIDER
    PhotoSlot pg, "代理CA記載なし", 49.68, 242.64, 454.32, 158.02, 16
    MarkBox pg, 374.32, 271.84, 125.39, 39.51
    Rule pg, 531.36, 130.32, 0, 293.76, DIVIDER, 1.1
    PutText pg, "4人目からは「＋」を押す", 560.16, 123.12, 367.2, 33.12, 19.8, PURPLE, True
    PutText pg, "追加欄が開きます。", 560.88, 167.76, 352.8, 28.08, 16
    PutText pg, "合計8人まで入力できます。", 560.88, 195.84, 352.8, 28.08, 16
    PhotoSlot pg, "代理CA名と＋ボタン", 560.88, 241.2, 174.24, 144.8, 12
    MarkBox pg, 701.7, 344.63, 31.82, 33.42
    ArrowRight pg, 745.2, 349.92, 29.52, 17.28
    Bar pg, 786.24, 224.64, 119.52, 184.74, DIVIDER
    PhotoSlot pg, "追加の代理CA", 787.68, 226.08, 116.64, 181.86, 12
    PutText pg, "1" & ChrW(&H301C) & "3人目", 560.88, 398.16, 198, 23.76, 13.2, PURPLE, True
    PutText pg, "4" & ChrW(&H301C) & "8人目", 787.68, 414.72, 129.6, 23.76, 13.2, PURPLE, True
    BottomNote pg, "「代理CA記載なし」にチェックすると、入力済みの代理CA名が消え、「代理＋Gメンション」も解除されます。", 444.24, 13.9, True
    SpeakerNotes pg, "公休または時短（時間外）の場合に使用します。" & _
        "代理CA欄には「不明」などの言葉を入力しないでください。代理CAがわからないときは、オプションから「代理CA記載なし」を選択します。"
End Sub

Private Sub DrawDetails(ByVal pg As Slide, ByVal book As Presentation)
    PageHeader pg, book, "メールメモと処理日時を入力し、タイプを選ぶ"
    Bar pg, 48.24, 114.84, 863.28, 223.46, DIVIDER
    PhotoSlot pg, "3欄とも「CALIBからコピペ」　タイプは「③ 代理対応」", 49.68, 116.28, 860.4, 220.58, 18
    Rule pg, 324, 352.8, 0, 84.96, DIVIDER, 1.1
    Rule pg, 593.28, 352.8, 0, 84.96, DIVIDER, 1.1
    PutText pg, "メールメモ・処理日時", 49.68, 346.32, 274.32, 33.12, 17.5, PURPLE, True
    PutText pg, "どちらも入力必須です。", 49.68, 377.64, 272.16, 23.4, 14.6
    PutText pg, "CALIBからそれぞれの欄に", 49.68, 401.04, 272.16, 23.4, 14.6
    PutText pg, "貼り付けます。", 49.68, 424.44, 272.16, 23.4, 14.6
    PutText pg, "タイプ", 342.72, 346.32, 248.4, 33.12, 17.5, PURPLE, True
    PutText pg, "依頼に合う項目を選びます。", 342.72, 377.64, 250.56, 23.4, 14.6
    PutText pg, "選択肢は出社状況や平日・", 342.72, 401.04, 250.56, 23.4, 14.6
    PutText pg, "土日祝によって変わります。", 342.72, 424.44, 250.56, 23.4, 14.6
    PutText pg, "期日または面接日程", 611.28, 346.32, 302.4, 33.12, 17.5, PURPLE, True
    PutText pg, "標準では任意です。必要に応じて", 611.28, 377.64, 304.56, 23.4, 13.7
    PutText pg, "CALIBから貼り付けます。「必須」なら", 611.28, 401.04, 304.56, 23.4, 13.7
    PutText pg, "入力し、「入力不要」なら空欄にします。", 611.28, 424.44, 304.56, 23.4, 13.7
    BottomNote pg, "メールメモには、個人情報や企業情報を記載しないでください。", 452.88, 15.5, True
    SpeakerNotes pg, "メールメモと処理日時はどちらも入力が必須です。" & _
        "CALIBからそれぞれの内容をコピーし、対応する欄に貼り付けます。「CALIBからコピペ」は未入力のときの案内です。画面例では「③ 代理対応」を選択しています。期日または面接日程は、タイプ選択後の表示に従って入力します。"
End Sub

Private Sub DrawMultiple(ByVal pg As Slide, ByVal book As Presentation)
    PageHeader pg, book, "最大3件の依頼をまとめて入力する"
    Bar pg, 575.28, 120.24, 331.92, 46.26, DIVIDER
    PhotoSlot pg, "2件目を入力", 576.72, 121.68, 329.04, 43.38, 12, 162
    MarkBox pg, 582.45, 124.14, 157.97, 37.65
    StepNumber pg, 1, 48.96, 126.72
    PutText pg, "「2件目を入力」を押す", 87.12, 123.84, 477.36, 33.12, 18.5, INK, True
    PutText pg, "3件目は「3件目を入力」で追加します。別のCAを指定する場合は、組織とCA名を個別に入力します。", 87.12, 164.16, 831.6, 28.08, 14.4
    Rule pg, 49.68, 202.32, 860.4, 0
    StepNumber pg, 2, 48.96, 214.56
    PutText pg, "直前と同じCAなら、同一CAの欄にチェックする", 87.12, 211.68, 826.56, 33.12, 18.5, INK, True
    PutText pg, "依頼2では「依頼1と同一CA」、依頼3では「依頼2と同一CA」を選びます。", 87.12, 244.8, 825.84, 25.92, 15.4
    Bar pg, 87.12, 281.88, 298.8, 118.24, DIVIDER
    PhotoSlot pg, "同一CAの選択前", 88.56, 283.32, 295.92, 115.36, 14
    MarkBox pg, 94.41, 369.42, 114.52, 22.57
    ArrowRight pg, 445.68, 324.72, 59.04, 30.24
    Bar pg, 568.08, 281.88, 298.8, 118.24, DIVIDER
    PhotoSlot pg, "同一CAの選択後", 569.52, 283.32, 295.92, 115.36, 14
    PutText pg, "引き継ぐ項目", 51.12, 408.96, 409.68, 23.76, 13.2, PURPLE, True
    PutText pg, "組織、CA名、出社状況、", 51.12, 438.48, 403.2, 25.56, 15.2
    PutText pg, "代理CA名、オプション", 51.12, 464.04, 403.2, 25.56, 15.2
    Rule pg, 439.2, 411.12, 0, 75.6, DIVIDER, 1.1
    PutText pg, "依頼ごとに入力する項目", 459.36, 408.96, 439.2, 23.76, 13.2, TEAL, True
    PutText pg, "メールメモ、処理日時、", 459.36, 438.48, 454.32, 25.56, 15.2
    PutText pg, "期日または面接日程、タイプ", 459.36, 464.04, 454.32, 25.56, 15.2
    SpeakerNotes pg, "別のCAへの依頼では、同一CAにチェックせず組織とCA名から入力します。" & _
        "チェック中に直前の依頼のCA情報を修正すると、引き継いだ欄にも反映されます。チェックを外すと、引き継いだ項目は空欄に戻ります。"
End Sub

Private Sub DrawCancel(ByVal pg As Slide, ByVal book As Presentation)
    PageHeader pg, book, "入力し直すときと、依頼を取り消すとき"
    PutText pg, "依頼2の右下にあるボタン", 49.68, 126.72, 450, 23.76, 13.2, PURPLE, True
    Bar pg, 48.24, 159.12, 475.92, 45.67, DIVIDER
    PhotoSlot pg, "依頼2の操作ボタン", 49.68, 160.56, 473.04, 42.79, 12
    MarkBox pg, 208.15, 163.73, 153.72, 36.45, PURPLE
    MarkBox pg, 363.46, 163.73, 153.72, 36.45
    PutText pg, "入力し直すときは「クリア」", 49.68, 226.08, 486, 33.12, 18.3, ORANGE, True
    PutText pg, "その依頼の入力内容を消します。", 50.4, 264.24, 471.6, 25.92, 15.6
    PutText pg, "依頼の枠は残るので、続けて入力できます。", 50.4, 290.16, 471.6, 25.92, 15.6
    PutText pg, "依頼2・3を取り消すとき", 49.68, 334.8, 482.4, 33.12, 18.3, PURPLE, True
    PutText pg, "「× この依頼を取り消す」を押し、", 50.4, 371.52, 468, 26.28, 15.6
    PutText pg, "確認画面で「取り消す」を選びます。", 50.4, 397.8, 468, 26.28, 15.6
    PutText pg, "取り消しの確認画面", 555.84, 126.72, 358.56, 23.76, 13.2, PURPLE, True
    PhotoSlot pg, "取り消し確認", 555.84, 160.56, 353.52, 172.68, 16
    MarkBox pg, 733.96, 284.97, 110.14, 38.75, PURPLE
    PutText pg, "取り消しをやめる場合は、", 557.28, 354.24, 356.4, 27, 15.5
    PutText pg, "「戻る」を押します。", 557.28, 381.24, 356.4, 27, 15.5
    BottomNote pg, "3件入力しているときに依頼2を取り消すと、依頼3が依頼2に繰り上がります。", 443.52, 15.5
    SpeakerNotes pg, "ここで取り消せるのは、まだ送信していない依頼2・3です。取り消し後は、残っている依頼の番号と内容を見直してから送信してください。"
End Sub

Private Sub DrawSend(ByVal pg As Slide, ByVal book As Presentation)
    PageHeader pg, book, "依頼内容を確認して送信する"
    PhotoSlot pg, "送信ボタン", 45.36, 119.88, 123.84, 41.08, 12
    PutText pg, "画面右下の「送信」を押します。", 192.96, 111.24, 715.68, 33.12, 17.7, INK, True
    PutText pg, "「入力確認」が出た場合は、9ページの手順で修正してください。", 192.96, 144.72, 715.68, 25.2, 14.2
    PhotoSlot pg, "送信前確認（メールメモは2件とも「☆～」）", 49.68, 183.6, 517.68, 241.8, 15
    MarkBox pg, 199.09, 378.22, 110.09, 37.35
    PutText pg, "依頼ごとに確認する内容", 598.32, 181.44, 315.36, 23.76, 13.2, PURPLE, True
    Bar pg, 601.2, 226.08, 6.84, 6.84, PURPLE
    PutText pg, "CA名と出社状況", 620.64, 215.28, 292.32, 28.8, 16.2, INK
    Bar pg, 601.2, 257.04, 6.84, 6.84, PURPLE
    PutText pg, "代理CA名とオプション", 620.64, 246.24, 292.32, 28.8, 16.2, INK
    Bar pg, 601.2, 288, 6.84, 6.84, PURPLE
    PutText pg, "メールメモの内容", 620.64, 277.2, 292.32, 28.8, 16.2, INK
    Rule pg, 598.32, 317.52, 311.76, 0
    PutText pg, "正しければ「はい」", 598.32, 330.48, 315.36, 33.12, 18.1, PURPLE, True
    PutText pg, "直す場合は「いいえ」で", 598.32, 367.92, 313.92, 25.92, 15.6
    PutText pg, "入力画面に戻ります。", 598.32, 393.84, 313.92, 25.92, 15.6
    BottomNote pg, "「メンション依頼が完了しました」と表示されたら、送信完了です。", 446.4, 16.5
    SpeakerNotes pg, "「はい」を選ぶと送信処理が始まります。" & _
        "入力欄が空に戻っても、送信完了の通知を確認してください。「入力確認」が出た場合は9ページ、未送信のお知らせが出た場合は10ページを参照してください。"
End Sub

Private Sub DrawValidation(ByVal pg As Slide, ByVal book As Presentation)
    PageHeader pg, book, "「入力確認」が出たら、赤枠の欄を修正する"
    PutText pg, "代理CA名に「不明」と入力した例", 49.68, 120.96, 460.8, 23.76, 13.2, PURPLE, True
    PhotoSlot pg, "代理CA名の入力確認", 49.68, 154.08, 406.8, 197.14, 15
    Bar pg, 48.24, 367.92, 160.56, 72.29, DIVIDER
    PhotoSlot pg, "赤枠の代理CA名", 49.68, 369.36, 157.68, 69.41, 12
    PutText pg, "「不明」「代理」「リベロ」", 221.76, 365.76, 261.36, 24.12, 14
    PutText pg, "「CA」「記載」「なし」を含むと", 221.76, 389.88, 261.36, 24.12, 14
    PutText pg, "入力エラーになります。", 221.76, 414, 261.36, 24.12, 14
    Rule pg, 487.44, 128.88, 0, 308.88, DIVIDER, 1.1
    StepNumber pg, 1, 511.92, 130.32
    PutText pg, "「OK」を押す", 550.08, 127.44, 365.76, 33.12, 18, INK, True
    PutText pg, "表示された依頼番号と、", 550.08, 164.16, 367.2, 27.72, 15.4
    PutText pg, "赤枠の付いた欄を確認します。", 550.08, 191.88, 367.2, 27.72, 15.4
    StepNumber pg, 2, 511.92, 234.72
    PutText pg, "代理CA名を修正する", 550.08, 231.84, 365.76, 33.12, 18, INK, True
    PutText pg, "個人名を入力します。名前が不明なら", 550.08, 268.56, 367.2, 27.72, 15.4
    PutText pg, "「代理CA記載なし」にチェックします。", 550.08, 296.28, 367.2, 27.72, 15.4
    StepNumber pg, 3, 511.92, 339.84
    PutText pg, "もう一度「送信」を押す", 550.08, 336.96, 365.76, 33.12, 18, INK, True
    PutText pg, "「送信前確認」で内容を確認し、", 550.08, 373.68, 367.2, 27.72, 15.4
    PutText pg, "問題がなければ「はい」を押します。", 550.08, 401.4, 367.2, 27.72, 15.4
    BottomNote pg, "貼り付けた文字の先頭に「=」「+」「-」「@」や、余分なタブ・改行がないかも確認してください。", 452.16, 14.1, True
    SpeakerNotes pg, "入力エラーは、送信を始める前の確認です。" & _
        "表示されたメッセージに従って入力内容を修正します。すでに送信操作が済んでいて未送信のお知らせが出ている場合は、次のページの再送手順を使います。"
End Sub

Private Sub DrawRetry(ByVal pg As Slide, ByVal book As Presentation)
    PageHeader pg, book, "未送信の依頼は「未送信を再送」から送る"
    Bar pg, 48.24, 154.8, 455.04, 72.24, DIVIDER
    PhotoSlot pg, "未送信を再送", 49.68, 156.24, 452.16, 69.36, 15
    PutText pg, "画面右下に未送信の件数が出た場合", 49.68, 122.4, 453.6, 23.76, 13.2, PURPLE, True
    Rule pg, 49.68, 259.92, 450.72, 0
    PutText pg, "自動再送中はそのまま待つ", 49.68, 281.52, 456.48, 33.12, 19, PURPLE, True
    PutText pg, "「自動再送中」や「再送中」の表示が消えるまで", 49.68, 325.44, 456.48, 29.16, 15.35
    PutText pg, "操作は不要です。何度も失敗する場合は、", 49.68, 354.6, 456.48, 29.16, 15.35
    PutText pg, "停止箇所やエラーコードを管理担当者に伝えます。", 49.68, 383.76, 456.48, 29.16, 15.35
    Rule pg, 527.76, 129.6, 0, 292.32, DIVIDER, 1.1
    StepNumber pg, 1, 551.52, 128.16
    PutText pg, "同じ拠点のフォームを開く", 589.68, 125.28, 328.32, 33.12, 18, INK, True
    PutText pg, "閉じていた場合は、送信時と同じ", 589.68, 162, 329.76, 27.72, 15.2
    PutText pg, "フォルダから開きます。", 589.68, 189.72, 329.76, 27.72, 15.2
    StepNumber pg, 2, 551.52, 231.12
    PutText pg, "赤い「未送信を再送」を押す", 589.68, 228.24, 328.32, 33.12, 18, INK, True
    PutText pg, "ボタンが表示されたら押します。", 589.68, 264.96, 329.76, 27.72, 15.2
    PutText pg, "依頼を入力し直す必要はありません。", 589.68, 292.68, 329.76, 27.72, 15.2
    StepNumber pg, 3, 551.52, 334.8
    PutText pg, "完了メッセージを確認する", 589.68, 331.92, 328.32, 33.12, 18, INK, True
    PutText pg, "「メンション依頼が完了しました」", 589.68, 368.64, 329.76, 27.72, 15.2
    PutText pg, "と表示されたら終了です。", 589.68, 396.36, 329.76, 27.72, 15.2
    BottomNote pg, "二重送信を防ぐため、同じ内容を入力し直して通常の「送信」を押さないでください。", 445.68, 15.1, True
    SpeakerNotes pg, "繰り返し失敗するときは、停止箇所やエラーコードが表示されていれば控え、管理担当者に相談してください。"
End Sub
