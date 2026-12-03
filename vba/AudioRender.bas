Attribute VB_Name = "AudioRender"
Option Explicit

' ---------------------------------------------------------------------------
' AudioRender.bas
' Spreadtracker renderer: reads patterns from TrackerCore, mixes four channels
' into a 16-bit mono WAV, then plays it with the Windows multimedia API.
'
' The sequencer is tick-driven, so Fxx speed/tempo changes take effect in the
' row where they occur. It renders note triggers, sample loops, arpeggio
' (0xx), portamento (1xx/2xx/3xx/5xx), vibrato (4xx/6xx), tremolo (7xx),
' sample offsets (9xx), volume slides (Axx/5xx/6xx), pattern jump/break
' (Bxx/Dxx), set volume (Cxx), common E subcommands (including EDx note delay)
' and speed/tempo (Fxx).
' MOD sample bytes are decoded as signed 8-bit PCM. The mixer uses linear
' interpolation and a short attack ramp. 8xx panning is parsed but inaudible
' because the output is mono.
' ---------------------------------------------------------------------------

#If VBA7 Then
    Private Declare PtrSafe Function sndPlaySound Lib "winmm.dll" Alias "sndPlaySoundA" ( _
        ByVal lpszSoundName As String, ByVal uFlags As Long) As Long
#Else
    Private Declare Function sndPlaySound Lib "winmm.dll" Alias "sndPlaySoundA" ( _
        ByVal lpszSoundName As String, ByVal uFlags As Long) As Long
#End If

Private Const SND_ASYNC As Long = &H1
Private Const SND_NODEFAULT As Long = &H2
Private Const AMIGA_CLOCK As Double = 7093789.2
' ProTracker 2.3D keeps an 8-bit phase counter, advances it by 4 * 4xx speed,
' and indexes a 32-step table with (phase \ 4) And 31. The table is unsigned;
' phases 128..255 make the oscillator negative. Waveforms 2 and 3 are square.
Private Const WAVE_PHASE_STEPS As Long = 256
Private Const WAVE_TABLE_STEPS As Long = 32
Private Const RAMP_TICKS As Double = 0.25

' Sequencer state. Kept at module level so ProcessRow and AdvanceRow can share
' it with the sample loop.
Private mTempo As Double
Private mPendingTempo As Double
Private mTicksPerRow As Long
Private mRate As Long
Private mFramesPerTick As Double
Private mOrders As Long
Private mOrderList() As Long
Private mOrderPos As Long
Private mRow As Long
Private mTick As Long
Private mEffectsTick As Long
Private mPendingJump As Long
Private mPendingBreak As Long
Private mDelayRows As Long
Private mCachedPattern As Long
Private mNotes() As TNote
Private mWave(0 To WAVE_TABLE_STEPS - 1) As Long
Private mSampleCache(1 To 31) As Variant
Private mSampleLoaded(1 To 31) As Boolean

' Per-channel voice state.
Private vActive(0 To CHANNEL_COUNT - 1) As Boolean
Private vData(0 To CHANNEL_COUNT - 1) As Variant
Private vLen(0 To CHANNEL_COUNT - 1) As Long
Private vPos(0 To CHANNEL_COUNT - 1) As Double
Private vPeriod(0 To CHANNEL_COUNT - 1) As Double
Private vTarget(0 To CHANNEL_COUNT - 1) As Double
Private vVol(0 To CHANNEL_COUNT - 1) As Single
Private vLoop(0 To CHANNEL_COUNT - 1) As Boolean
Private vRepStart(0 To CHANNEL_COUNT - 1) As Long
Private vRepEnd(0 To CHANNEL_COUNT - 1) As Long
Private vFine(0 To CHANNEL_COUNT - 1) As Long
Private vArpUp(0 To CHANNEL_COUNT - 1) As Long
Private vArpDown(0 To CHANNEL_COUNT - 1) As Long
Private vSlideUp(0 To CHANNEL_COUNT - 1) As Long
Private vSlideDown(0 To CHANNEL_COUNT - 1) As Long
Private vPortUp(0 To CHANNEL_COUNT - 1) As Long
Private vPortDown(0 To CHANNEL_COUNT - 1) As Long
Private vPortSpeed(0 To CHANNEL_COUNT - 1) As Long
Private vPortActive(0 To CHANNEL_COUNT - 1) As Boolean
Private vPortDir(0 To CHANNEL_COUNT - 1) As Long
Private vVibSpeed(0 To CHANNEL_COUNT - 1) As Long
Private vVibDepth(0 To CHANNEL_COUNT - 1) As Long
Private vVibActive(0 To CHANNEL_COUNT - 1) As Boolean
Private vVibPos(0 To CHANNEL_COUNT - 1) As Long
Private vVibWave(0 To CHANNEL_COUNT - 1) As Long ' E4x low nibble: waveform + hold bit
Private vTremSpeed(0 To CHANNEL_COUNT - 1) As Long
Private vTremDepth(0 To CHANNEL_COUNT - 1) As Long
Private vTremActive(0 To CHANNEL_COUNT - 1) As Boolean
Private vTremPos(0 To CHANNEL_COUNT - 1) As Long
Private vTremWave(0 To CHANNEL_COUNT - 1) As Long ' E7x high-nibble value: waveform + hold bit
Private vCutTick(0 To CHANNEL_COUNT - 1) As Long
Private vDelayTick(0 To CHANNEL_COUNT - 1) As Long ' EDx retrigger tick, -1 = none
Private vSampleOffset(0 To CHANNEL_COUNT - 1) As Long ' 9xx memory, bytes
Private vSampleStart(0 To CHANNEL_COUNT - 1) As Long ' PT2 n_start byte offset
Private vSampleLength(0 To CHANNEL_COUNT - 1) As Long ' PT2 n_length * 2 bytes
Private vPlayEnd(0 To CHANNEL_COUNT - 1) As Long ' end byte of active DMA block
' PT2 loads EDx note data and the new loop pointer at tick 0, but leaves the
' old current block playing until the delayed retrigger on tick x.
Private vPendingData(0 To CHANNEL_COUNT - 1) As Variant
Private vPendingPeriod(0 To CHANNEL_COUNT - 1) As Double
Private vPendingLoop(0 To CHANNEL_COUNT - 1) As Boolean
Private vPendingRepStart(0 To CHANNEL_COUNT - 1) As Long
Private vPendingRepEnd(0 To CHANNEL_COUNT - 1) As Long
Private vPendingFine(0 To CHANNEL_COUNT - 1) As Long
Private vPendingStart(0 To CHANNEL_COUNT - 1) As Long
Private vPendingLength(0 To CHANNEL_COUNT - 1) As Long
' PT2's setDMA rewrites AUDxLST/AUDxLCH at tick 0 even when EDx delays DMA.
Private vNextData(0 To CHANNEL_COUNT - 1) As Variant
Private vNextLoop(0 To CHANNEL_COUNT - 1) As Boolean
Private vNextRepStart(0 To CHANNEL_COUNT - 1) As Long
Private vNextRepEnd(0 To CHANNEL_COUNT - 1) As Long
Private vLoopSwapPending(0 To CHANNEL_COUNT - 1) As Boolean
Private vRamp(0 To CHANNEL_COUNT - 1) As Long

' ---------------------------------------------------------------------------
' Public entry points
' ---------------------------------------------------------------------------

Public Sub RenderAndPlay()
    Dim wavPath As String
    wavPath = RenderSongToWav()
    If Len(wavPath) = 0 Then Exit Sub

    If sndPlaySound(wavPath, SND_ASYNC Or SND_NODEFAULT) = 0 Then
        MsgBox "Render succeeded but playback failed: " & wavPath, vbExclamation, "Spreadtracker"
    End If
End Sub

Public Sub StopPlayback()
    sndPlaySound vbNullString, SND_ASYNC Or SND_NODEFAULT
End Sub

Public Function RenderSongToWav() As String
    On Error GoTo Fail

    mTempo = GetDoubleSetting("TempoBPM")
    mPendingTempo = -1#
    mTicksPerRow = CLng(GetDoubleSetting("SpeedTicks"))
    mRate = GetLongSetting("SampleRateHz")
    mOrders = GetLongSetting("RenderOrders")

    If mTempo <= 0# Then mTempo = 125#
    If mTicksPerRow < 1 Then mTicksPerRow = 6
    If mRate < 8000 Then mRate = 22050
    If mOrders < 1 Then mOrders = 1

    mFramesPerTick = mRate * 5# / (mTempo * 2#)
    mOrderList = GetOrderList()
    If mOrders > UBound(mOrderList) + 1 Then mOrders = UBound(mOrderList) + 1
    If mOrders < 1 Then Err.Raise vbObjectError + 1, , "The order list is empty"

    InitMixer

    ' Upper bound for dynamic speed changes; F20-FF may lower the BPM.
    Dim worstBpm As Double
    worstBpm = mTempo
    If worstBpm > 32# Then worstBpm = 32#
    Dim widestRow As Long
    widestRow = mTicksPerRow
    If widestRow < 31 Then widestRow = 31
    Dim maxFrames As Long
    maxFrames = CLng(mOrders * PATTERN_ROWS * widestRow * 5# / (2# * worstBpm) * mRate) + mRate
    If maxFrames < 1 Then maxFrames = 1

    Dim mix() As Single
    ReDim mix(0 To maxFrames - 1)

    mOrderPos = 0
    mRow = 0
    mTick = 0
    mEffectsTick = -1
    mPendingJump = -1
    mPendingBreak = -1
    mDelayRows = 0
    mCachedPattern = -1

    Dim frameCount As Long
    Dim tickPhase As Double
    Dim acc As Double
    Dim ch As Long
    frameCount = 0
    tickPhase = 0#

    ProcessRow

    Do While mOrderPos < mOrders And frameCount < maxFrames
        ' Continuous effects run once per tick, not once per output frame.
        If mTick <> mEffectsTick Then
            mEffectsTick = mTick
            If mTick > 0 Then
                For ch = 0 To CHANNEL_COUNT - 1
                    If vDelayTick(ch) >= 0 Then
                        If mTick = vDelayTick(ch) Then
                            ' EDx: install the note data loaded at tick 0 and
                            ' restart DMA without touching LFO state.
                            vData(ch) = vPendingData(ch)
                            vLen(ch) = SampleDataLength(vData(ch))
                            vLoop(ch) = vPendingLoop(ch)
                            vRepStart(ch) = vPendingRepStart(ch)
                            vRepEnd(ch) = vPendingRepEnd(ch)
                            vFine(ch) = vPendingFine(ch)
                            vSampleStart(ch) = vPendingStart(ch)
                            vSampleLength(ch) = vPendingLength(ch)
                            vNextData(ch) = vData(ch)
                            vNextLoop(ch) = vLoop(ch)
                            vNextRepStart(ch) = vRepStart(ch)
                            vNextRepEnd(ch) = vRepEnd(ch)
                            vLoopSwapPending(ch) = False
                            If vPendingPeriod(ch) > 0# Then vPeriod(ch) = vPendingPeriod(ch)
                            vActive(ch) = HasSampleData(vData(ch))
                            vPos(ch) = CDbl(vPendingStart(ch))
                            If vActive(ch) Then
                                vPlayEnd(ch) = vPendingStart(ch) + vPendingLength(ch)
                                If vPlayEnd(ch) > vLen(ch) Then vPlayEnd(ch) = vLen(ch)
                            Else
                                vPlayEnd(ch) = 0
                            End If
                            vCutTick(ch) = -1
                            vRamp(ch) = CLng(RAMP_TICKS * mFramesPerTick)
                            vDelayTick(ch) = -1
                            vPendingData(ch) = Empty
                            vPendingPeriod(ch) = 0#
                            vPendingStart(ch) = 0
                            vPendingLength(ch) = 0
                            GoTo NextTickChannel
                        End If
                    End If
                    If vActive(ch) Then ApplyTickEffects ch
NextTickChannel:
                Next ch
            End If
        End If

        acc = 0#
        acc = acc + MixFrame(mTick)
        mix(frameCount) = CSng(acc)
        frameCount = frameCount + 1

        tickPhase = tickPhase + 1#
        Do While tickPhase >= mFramesPerTick And mOrderPos < mOrders
            tickPhase = tickPhase - mFramesPerTick
            If mPendingTempo > 0# Then
                mTempo = mPendingTempo
                mFramesPerTick = mRate * 5# / (mTempo * 2#)
                mPendingTempo = -1#
            End If
            mTick = mTick + 1
            If mTick >= mTicksPerRow Then AdvanceRow
        Loop
    Loop

    Dim wavPath As String
    wavPath = ResolvePath(GetTextSetting("WavOutPath"))
    If Len(wavPath) = 0 Then wavPath = ThisWorkbook.Path & Application.PathSeparator & "spreadtracker.wav"
    WriteWav wavPath, mix, frameCount, mRate

    RenderSongToWav = wavPath
    Exit Function

Fail:
    MsgBox "WAV render failed: " & Err.Description, vbExclamation, "Spreadtracker"
    RenderSongToWav = vbNullString
End Function

' ---------------------------------------------------------------------------
' Sequencer
' ---------------------------------------------------------------------------

Private Sub InitMixer()
    ' ProTracker 2.3D's 32-step oscillator table (see THIRD_PARTY_NOTICES.md).
    mWave(0) = 0: mWave(1) = 24: mWave(2) = 49: mWave(3) = 74
    mWave(4) = 97: mWave(5) = 120: mWave(6) = 141: mWave(7) = 161
    mWave(8) = 180: mWave(9) = 197: mWave(10) = 212: mWave(11) = 224
    mWave(12) = 235: mWave(13) = 244: mWave(14) = 250: mWave(15) = 253
    mWave(16) = 255: mWave(17) = 253: mWave(18) = 250: mWave(19) = 244
    mWave(20) = 235: mWave(21) = 224: mWave(22) = 212: mWave(23) = 197
    mWave(24) = 180: mWave(25) = 161: mWave(26) = 141: mWave(27) = 120
    mWave(28) = 97: mWave(29) = 74: mWave(30) = 49: mWave(31) = 24

    Dim ch As Long
    For ch = 0 To CHANNEL_COUNT - 1
        vActive(ch) = False
        vData(ch) = Empty
        vLen(ch) = 0
        vPos(ch) = 0#
        vPeriod(ch) = 0#
        vTarget(ch) = 0#
        vVol(ch) = 0!
        vLoop(ch) = False
        vRepStart(ch) = 0
        vRepEnd(ch) = 0
        vFine(ch) = 0
        vArpUp(ch) = 0
        vArpDown(ch) = 0
        vSlideUp(ch) = 0
        vSlideDown(ch) = 0
        vPortUp(ch) = 0
        vPortDown(ch) = 0
        vPortSpeed(ch) = 0
        vPortActive(ch) = False
        vPortDir(ch) = 0
        vVibSpeed(ch) = 0
        vVibDepth(ch) = 0
        vVibActive(ch) = False
        vVibPos(ch) = 0
        vVibWave(ch) = 0
        vTremSpeed(ch) = 0
        vTremDepth(ch) = 0
        vTremActive(ch) = False
        vTremPos(ch) = 0
        vTremWave(ch) = 0
        vCutTick(ch) = -1
        vDelayTick(ch) = -1
        vSampleOffset(ch) = 0
        vSampleStart(ch) = 0
        vSampleLength(ch) = 0
        vPlayEnd(ch) = 0
        vPendingData(ch) = Empty
        vPendingPeriod(ch) = 0#
        vPendingLoop(ch) = False
        vPendingRepStart(ch) = 0
        vPendingRepEnd(ch) = 0
        vPendingFine(ch) = 0
        vPendingStart(ch) = 0
        vPendingLength(ch) = 0
        vNextData(ch) = Empty
        vNextLoop(ch) = False
        vNextRepStart(ch) = 0
        vNextRepEnd(ch) = 0
        vLoopSwapPending(ch) = False
        vRamp(ch) = 0
    Next ch

    Dim i As Long
    For i = 1 To 31
        mSampleLoaded(i) = False
        mSampleCache(i) = Empty
    Next i
End Sub

Private Function PeriodRow(ByVal finetune As Long) As Variant
    ' PT2 period rows for finetunes 0..7 and -8..-1, from pt2-clone
    ' (BSD-3-Clause; see THIRD_PARTY_NOTICES.md).
    Select Case finetune And &HF
        Case 0: PeriodRow = Array(856, 808, 762, 720, 678, 640, 604, 570, 538, 508, 480, 453, 428, 404, 381, 360, 339, 320, 302, 285, 269, 254, 240, 226, 214, 202, 190, 180, 170, 160, 151, 143, 135, 127, 120, 113, 0)
        Case 1: PeriodRow = Array(850, 802, 757, 715, 674, 637, 601, 567, 535, 505, 477, 450, 425, 401, 379, 357, 337, 318, 300, 284, 268, 253, 239, 225, 213, 201, 189, 179, 169, 159, 150, 142, 134, 126, 119, 113, 0)
        Case 2: PeriodRow = Array(844, 796, 752, 709, 670, 632, 597, 563, 532, 502, 474, 447, 422, 398, 376, 355, 335, 316, 298, 282, 266, 251, 237, 224, 211, 199, 188, 177, 167, 158, 149, 141, 133, 125, 118, 112, 0)
        Case 3: PeriodRow = Array(838, 791, 746, 704, 665, 628, 592, 559, 528, 498, 470, 444, 419, 395, 373, 352, 332, 314, 296, 280, 264, 249, 235, 222, 209, 198, 187, 176, 166, 157, 148, 140, 132, 125, 118, 111, 0)
        Case 4: PeriodRow = Array(832, 785, 741, 699, 660, 623, 588, 555, 524, 495, 467, 441, 416, 392, 370, 350, 330, 312, 294, 278, 262, 247, 233, 220, 208, 196, 185, 175, 165, 156, 147, 139, 131, 124, 117, 110, 0)
        Case 5: PeriodRow = Array(826, 779, 736, 694, 655, 619, 584, 551, 520, 491, 463, 437, 413, 390, 368, 347, 328, 309, 292, 276, 260, 245, 232, 219, 206, 195, 184, 174, 164, 155, 146, 138, 130, 123, 116, 109, 0)
        Case 6: PeriodRow = Array(820, 774, 730, 689, 651, 614, 580, 547, 516, 487, 460, 434, 410, 387, 365, 345, 325, 307, 290, 274, 258, 244, 230, 217, 205, 193, 183, 172, 163, 154, 145, 137, 129, 122, 115, 109, 0)
        Case 7: PeriodRow = Array(814, 768, 725, 684, 646, 610, 575, 543, 513, 484, 457, 431, 407, 384, 363, 342, 323, 305, 288, 272, 256, 242, 228, 216, 204, 192, 181, 171, 161, 152, 144, 136, 128, 121, 114, 108, 0)
        Case 8: PeriodRow = Array(907, 856, 808, 762, 720, 678, 640, 604, 570, 538, 508, 480, 453, 428, 404, 381, 360, 339, 320, 302, 285, 269, 254, 240, 226, 214, 202, 190, 180, 170, 160, 151, 143, 135, 127, 120, 0)
        Case 9: PeriodRow = Array(900, 850, 802, 757, 715, 675, 636, 601, 567, 535, 505, 477, 450, 425, 401, 379, 357, 337, 318, 300, 284, 268, 253, 238, 225, 212, 200, 189, 179, 169, 159, 150, 142, 134, 126, 119, 0)
        Case 10: PeriodRow = Array(894, 844, 796, 752, 709, 670, 632, 597, 563, 532, 502, 474, 447, 422, 398, 376, 355, 335, 316, 298, 282, 266, 251, 237, 223, 211, 199, 188, 177, 167, 158, 149, 141, 133, 125, 118, 0)
        Case 11: PeriodRow = Array(887, 838, 791, 746, 704, 665, 628, 592, 559, 528, 498, 470, 444, 419, 395, 373, 352, 332, 314, 296, 280, 264, 249, 235, 222, 209, 198, 187, 176, 166, 157, 148, 140, 132, 125, 118, 0)
        Case 12: PeriodRow = Array(881, 832, 785, 741, 699, 660, 623, 588, 555, 524, 494, 467, 441, 416, 392, 370, 350, 330, 312, 294, 278, 262, 247, 233, 220, 208, 196, 185, 175, 165, 156, 147, 139, 131, 123, 117, 0)
        Case 13: PeriodRow = Array(875, 826, 779, 736, 694, 655, 619, 584, 551, 520, 491, 463, 437, 413, 390, 368, 347, 328, 309, 292, 276, 260, 245, 232, 219, 206, 195, 184, 174, 164, 155, 146, 138, 130, 123, 116, 0)
        Case 14: PeriodRow = Array(868, 820, 774, 730, 689, 651, 614, 580, 547, 516, 487, 460, 434, 410, 387, 365, 345, 325, 307, 290, 274, 258, 244, 230, 217, 205, 193, 183, 172, 163, 154, 145, 137, 129, 122, 115, 0)
        Case 15: PeriodRow = Array(862, 814, 768, 725, 684, 646, 610, 575, 543, 513, 484, 457, 431, 407, 384, 363, 342, 323, 305, 288, 272, 256, 242, 228, 216, 203, 192, 181, 171, 161, 152, 144, 136, 128, 121, 114, 0)
    End Select
End Function

Private Function PeriodForNote(ByVal note As Long, ByVal finetune As Long) As Double
    ' PT2 finds a note's base-table index first, then reads that index from the
    ' sample's finetuned row. This differs from searching the finetuned row for
    ' the nearest lower period when the finetune is negative.
    Dim rawNote As Long
    Dim noteIndex As Long
    Dim baseTable As Variant
    Dim table As Variant
    baseTable = PeriodRow(0)
    table = PeriodRow(finetune)
    rawNote = note And &HFFF
    For noteIndex = 0 To 36
        If rawNote >= CLng(baseTable(noteIndex)) Then Exit For
    Next noteIndex
    PeriodForNote = CDbl(table(noteIndex))
End Function

Private Function PortaPeriodForNote(ByVal note As Long, ByVal finetune As Long) As Double
    ' PT2's setTonePorta searches the finetuned row directly and decrements the
    ' index once for negative finetunes.
    Dim rawNote As Long
    Dim i As Long
    Dim table As Variant
    table = PeriodRow(finetune)
    rawNote = note And &HFFF
    For i = 0 To 36
        If rawNote >= CLng(table(i)) Then Exit For
    Next i
    If (finetune And &H8) <> 0 And i > 0 Then i = i - 1
    PortaPeriodForNote = CDbl(table(i))
End Function

Private Function HasSampleData(ByRef dataVar As Variant) As Boolean
    If (VarType(dataVar) And vbArray) <> 0 Then
        HasSampleData = (UBound(dataVar) >= LBound(dataVar))
    End If
End Function

Private Function SampleDataLength(ByRef dataVar As Variant) As Long
    If (VarType(dataVar) And vbArray) <> 0 Then
        SampleDataLength = UBound(dataVar) - LBound(dataVar) + 1
    End If
End Function

Private Sub ApplySampleOffset(ByVal ch As Long, ByVal param As Long)
    If param > 0 Then vSampleOffset(ch) = CLng(param) * 256
    Dim offset As Long
    offset = vSampleOffset(ch)
    If offset < vSampleLength(ch) Then
        vSampleLength(ch) = vSampleLength(ch) - offset
        vSampleStart(ch) = vSampleStart(ch) + offset
    Else
        ' PT2 sets n_length = 1 word (2 bytes) on an oversized offset,
        ' keeping n_start and the loop pointer intact.
        vSampleLength(ch) = 2
    End If
End Sub

Private Sub SetTonePorta(ByVal ch As Long, ByVal rawPeriod As Long, ByVal finetune As Long)
    Dim target As Double
    target = PortaPeriodForNote(rawPeriod, finetune)
    vTarget(ch) = target
    vPortDir(ch) = 0
    If vPeriod(ch) = target Then
        vTarget(ch) = 0#
    ElseIf vPeriod(ch) > target Then
        vPortDir(ch) = 1
    End If
End Sub

Private Sub TriggerVoice(ByVal ch As Long, ByVal rawPeriod As Long, ByVal noteFine As Long, ByVal effect As Long, ByVal param As Long)
    If effect = 9 Then ApplySampleOffset ch, param
    vPeriod(ch) = PeriodForNote(rawPeriod, noteFine)
    If (vVibWave(ch) And &H4) = 0 Then vVibPos(ch) = 0
    If (vTremWave(ch) And &H4) = 0 Then vTremPos(ch) = 0
    vCutTick(ch) = -1
    vActive(ch) = True
    vPos(ch) = CDbl(vSampleStart(ch))
    vPlayEnd(ch) = vSampleStart(ch) + vSampleLength(ch)
    If vPlayEnd(ch) > vLen(ch) Then vPlayEnd(ch) = vLen(ch)
    vRamp(ch) = CLng(RAMP_TICKS * mFramesPerTick)
    If effect = 9 Then ApplySampleOffset ch, param
End Sub

Private Sub ProcessRow()
    If mOrderPos >= mOrders Then Exit Sub

    If mPendingBreak >= 0 Then
        mOrderPos = mOrderPos + 1
        mRow = mPendingBreak
        If mRow >= PATTERN_ROWS Then mRow = PATTERN_ROWS - 1
        mPendingBreak = -1
    End If

    If mOrderPos >= mOrders Then Exit Sub

    Dim patternIndex As Long
    patternIndex = mOrderList(mOrderPos)
    If patternIndex <> mCachedPattern Then
        ReadPattern patternIndex, mNotes
        mCachedPattern = patternIndex
    End If

    If mRow >= PATTERN_ROWS Then Exit Sub

    Dim ch As Long, e As Long, p As Long, hi As Long, lo As Long, noteFine As Long
    Dim delayed As Boolean
    Dim cell As TNote
    Dim inst As TInstrument

    For ch = 0 To CHANNEL_COUNT - 1
        cell = mNotes(mRow, ch)
        e = cell.Effect
        p = cell.Param
        hi = p \ 16
        lo = p Mod 16
        ' EDx belongs to this row only.
        vDelayTick(ch) = -1
        vPendingData(ch) = Empty
        vPendingPeriod(ch) = 0#
        vPendingStart(ch) = 0
        vPendingLength(ch) = 0
        vNextData(ch) = vData(ch)
        vNextLoop(ch) = vLoop(ch)
        vNextRepStart(ch) = vRepStart(ch)
        vNextRepEnd(ch) = vRepEnd(ch)
        vLoopSwapPending(ch) = False
        delayed = (e = 14 And hi = 13)

        ' OpenMPT clears the vibrato/tremolo flags at every row boundary; only
        ' a 4xx/6xx/7xx command on this row turns the oscillator back on. Speed
        ' and depth stay in effect memory, but the LFO must stop otherwise.
        vPortActive(ch) = (e = 3 Or e = 5)
        vVibActive(ch) = (e = 4 Or e = 6)
        vTremActive(ch) = (e = 7)

        If cell.Sample > 0 Then
            inst = GetInstrument(cell.Sample)
            If Not mSampleLoaded(cell.Sample) Then
                mSampleCache(cell.Sample) = GetSampleBytes(cell.Sample)
                mSampleLoaded(cell.Sample) = True
            End If

            Dim sampleBytes As Long
            Dim sampleLoop As Boolean
            Dim sampleRepStart As Long
            Dim sampleRepEnd As Long
            Dim sampleFine As Long
            Dim sampleNoteFine As Long
            Dim sampleLength As Long

            sampleBytes = SampleDataLength(mSampleCache(cell.Sample))
            If sampleBytes = 0 Then
                vActive(ch) = False
                GoTo NextChannel
            End If

            sampleLoop = inst.RepeatLength > 2
            sampleRepStart = inst.RepeatStart
            If sampleLoop Then
                sampleRepEnd = inst.RepeatStart + inst.RepeatLength
                If sampleRepEnd > sampleBytes Then sampleRepEnd = sampleBytes
            Else
                sampleRepEnd = sampleBytes
            End If
            sampleFine = inst.Finetune And &HF
            sampleNoteFine = sampleFine
            If e = 14 And hi = 5 Then sampleNoteFine = lo

            If sampleLoop And sampleRepStart > 0 Then
                sampleLength = sampleRepEnd
            Else
                sampleLength = sampleBytes
            End If
            vSampleStart(ch) = 0
            vSampleLength(ch) = sampleLength

            ' PT2 writes the newly selected sample's volume at tick 0 even
            ' when EDx postpones the sample pointer and period.
            vVol(ch) = CSng(inst.Volume / 64#)

            If delayed Then
                ' setDMA writes the delayed sample's loop pointer at tick 0,
                ' but noteDelay does not restart DMA until tick x. ED0 has no
                ' later tick, so it only updates the loop pointer.
                vNextData(ch) = mSampleCache(cell.Sample)
                vNextLoop(ch) = sampleLoop
                vNextRepStart(ch) = sampleRepStart
                vNextRepEnd(ch) = sampleRepEnd
                vLoopSwapPending(ch) = True
                If cell.Period > 0 Then
                    vCutTick(ch) = -1
                    If lo > 0 Then
                        vDelayTick(ch) = lo
                        vPendingData(ch) = mSampleCache(cell.Sample)
                        vPendingPeriod(ch) = PeriodForNote(cell.Period, sampleNoteFine)
                        vPendingLoop(ch) = sampleLoop
                        vPendingRepStart(ch) = sampleRepStart
                        vPendingRepEnd(ch) = sampleRepEnd
                        vPendingFine(ch) = sampleFine
                        vPendingStart(ch) = 0
                        vPendingLength(ch) = sampleLength
                    End If
                End If
            Else
                ' PT2 loads the sample pointer, loop and finetune from the cell
                ' even when there is no note. An idle channel stays idle, but
                ' the selected sample is ready for a later note without one.
                vData(ch) = mSampleCache(cell.Sample)
                vLen(ch) = sampleBytes
                vLoop(ch) = sampleLoop
                vRepStart(ch) = sampleRepStart
                vRepEnd(ch) = sampleRepEnd
                vFine(ch) = sampleFine
                vNextData(ch) = vData(ch)
                vNextLoop(ch) = sampleLoop
                vNextRepStart(ch) = sampleRepStart
                vNextRepEnd(ch) = sampleRepEnd

                If cell.Period > 0 Then
                    If e = 3 Or e = 5 Then
                        ' Tone portamento sets a target without retriggering
                        ' DMA, resetting LFO phases, or starting an idle voice.
                        SetTonePorta ch, cell.Period, sampleNoteFine
                        If sampleLoop Then vPlayEnd(ch) = sampleRepEnd Else vPlayEnd(ch) = sampleBytes
                    Else
                        ' PT2's playVoice calls checkMoreEffects (9xx) before
                        ' setPeriod, then setPeriod calls checkMoreEffects again.
                        TriggerVoice ch, cell.Period, sampleNoteFine, e, p
                    End If
                Else
                    If sampleLoop Then vPlayEnd(ch) = sampleRepEnd Else vPlayEnd(ch) = sampleBytes
                    If e = 9 Then ApplySampleOffset ch, p
                End If
            End If
        ElseIf cell.Period > 0 And cell.Sample = 0 And HasSampleData(vData(ch)) Then
            ' A note without a sample number still retriggers the selected
            ' sample in PT2, except for tone portamento which only retargets
            ' the slide.
            noteFine = vFine(ch)
            If e = 14 And hi = 5 Then noteFine = lo
            If delayed Then
                ' The loop pointer stays on the selected sample. ED0 only
                ' clears the old cut command; there is no tick to retrigger.
                vCutTick(ch) = -1
                If lo > 0 Then
                    vDelayTick(ch) = lo
                    vPendingData(ch) = vData(ch)
                    vPendingPeriod(ch) = PeriodForNote(cell.Period, noteFine)
                    vPendingLoop(ch) = vLoop(ch)
                    vPendingRepStart(ch) = vRepStart(ch)
                    vPendingRepEnd(ch) = vRepEnd(ch)
                    vPendingFine(ch) = vFine(ch)
                    vPendingStart(ch) = vSampleStart(ch)
                    vPendingLength(ch) = vSampleLength(ch)
                End If
            ElseIf e = 3 Or e = 5 Then
                SetTonePorta ch, cell.Period, noteFine
            Else
                TriggerVoice ch, cell.Period, noteFine, e, p
            End If
        ElseIf e = 9 Then
            ' 9xx without a note updates memory and selected start/length
            ' without retriggering or jumping the currently playing voice.
            ApplySampleOffset ch, p
        End If

        If e = 0 Then
            vArpUp(ch) = hi
            vArpDown(ch) = lo
        Else
            vArpUp(ch) = 0
            vArpDown(ch) = 0
        End If

        If e = 1 Then
            vPortUp(ch) = p
        Else
            vPortUp(ch) = 0
        End If
        If e = 2 Then
            vPortDown(ch) = p
        Else
            vPortDown(ch) = 0
        End If
        If e = 3 And p > 0 Then vPortSpeed(ch) = p

        If e = 4 Then
            ' 6xy only volume-slides; its nibbles are not vibrato settings.
            ' Protracker keeps the last 4xy speed/depth as vibrato memory.
            If hi > 0 Then vVibSpeed(ch) = hi
            If lo > 0 Then vVibDepth(ch) = lo
        End If
        If e = 7 Then
            If hi > 0 Then vTremSpeed(ch) = hi
            If lo > 0 Then vTremDepth(ch) = lo
        End If

        If e = 10 Or e = 5 Or e = 6 Then
            ' MOD/XM volume slides use nibble priority: a non-zero high nibble
            ' means slide up and the low nibble is ignored.
            If hi > 0 Then
                vSlideUp(ch) = hi
                vSlideDown(ch) = 0
            Else
                vSlideUp(ch) = 0
                vSlideDown(ch) = lo
            End If
        Else
            vSlideUp(ch) = 0
            vSlideDown(ch) = 0
        End If

        If e = 12 Then
            vVol(ch) = CSng(p / 64#)
        End If

        ' Global effects run even when this channel is silent.
        If e = 11 Then
            mPendingJump = p
            If mPendingJump > UBound(mOrderList) Then mPendingJump = UBound(mOrderList)
        ElseIf e = 13 And mPendingJump < 0 Then
            ' ProTracker interprets Dxx as BCD and maps values above the last
            ' row back to row 0, rather than clamping to row 63.
            Dim bcdBreak As Long
            bcdBreak = (hi * 10) + lo
            If bcdBreak < PATTERN_ROWS Then
                mPendingBreak = bcdBreak
            Else
                mPendingBreak = 0
            End If
        ElseIf e = 15 And p > 0 Then
            If p <= &H1F Then
                mTicksPerRow = p
            Else
                ' PT's CIA tempo change is delayed until the next tick.
                mPendingTempo = CDbl(p)
            End If
        End If

        ' EEx - pattern delay is global, so handle it before the active check.
        If e = 14 And hi = &HE Then mDelayRows = lo

        If Not vActive(ch) Then GoTo NextChannel

        If e = 14 Then
            Select Case hi
                Case &H1  ' E1x - fine portamento up
                    vPeriod(ch) = MaxDbl(113#, vPeriod(ch) - lo)
                Case &H2  ' E2x - fine portamento down
                    vPeriod(ch) = MinDbl(856#, vPeriod(ch) + lo)
                Case &H4  ' E4x - vibrato waveform/phase control
                    vVibWave(ch) = lo
                Case &H5  ' E5x - set finetune
                    vFine(ch) = lo And &HF
                Case &H7  ' E7x - tremolo waveform/phase control
                    vTremWave(ch) = lo
                Case &H9  ' E9x - retrigger sample
                    ' PT2's doRetrg restarts the sample without resetting LFOs.
                    vPos(ch) = CDbl(vSampleStart(ch))
                    If HasSampleData(vData(ch)) Then
                        vPlayEnd(ch) = vSampleStart(ch) + vSampleLength(ch)
                        If vPlayEnd(ch) > vLen(ch) Then vPlayEnd(ch) = vLen(ch)
                    Else
                        vPlayEnd(ch) = 0
                    End If
                Case &HA  ' EAx - fine volume slide up by x on tick 0
                    vVol(ch) = CSng(Clamp01(CDbl(vVol(ch)) + CDbl(lo) / 64#))
                Case &HB  ' EBx - fine volume slide down by x on tick 0
                    vVol(ch) = CSng(Clamp01(CDbl(vVol(ch)) - CDbl(lo) / 64#))
                Case &HC  ' ECx - note cut after x ticks
                    vCutTick(ch) = lo
            End Select
        End If

NextChannel:
    Next ch
End Sub

Private Sub AdvanceRow()
    If mDelayRows > 0 Then
        mDelayRows = mDelayRows - 1
        mTick = 0
        Exit Sub
    End If

    If mPendingJump >= 0 Then
        If mRow < PATTERN_ROWS - 1 Then
            mRow = mRow + 1
        Else
            If mOrderPos + 1 >= mOrders Then
                ' A Bxx on the final requested order ends the song rather than
                ' looping back until the frame cap.
                mOrderPos = mOrders
            Else
                mOrderPos = mPendingJump
                If mOrderPos > mOrders - 1 Then mOrderPos = mOrders - 1
            End If
            mRow = 0
            mPendingJump = -1
        End If
    ElseIf mPendingBreak < 0 Then
        ' A pending Dxx is consumed by ProcessRow at the start of the next row.
        mRow = mRow + 1
        If mRow >= PATTERN_ROWS Then
            mRow = 0
            mOrderPos = mOrderPos + 1
        End If
    End If

    mTick = 0
    If mOrderPos < mOrders Then ProcessRow
End Sub

' ---------------------------------------------------------------------------
' Mixer
' ---------------------------------------------------------------------------

Private Function VoiceBoundary(ByVal ch As Long) As Long
    If vPlayEnd(ch) > 0 Then
        VoiceBoundary = vPlayEnd(ch)
    ElseIf vLoop(ch) Then
        VoiceBoundary = vRepEnd(ch)
    Else
        VoiceBoundary = vLen(ch)
    End If
End Function

Private Sub ApplyLoopPointer(ByVal ch As Long)
    If Not vActive(ch) Then Exit Sub
    If Not HasSampleData(vData(ch)) Then Exit Sub

    Dim boundary As Double
    boundary = CDbl(VoiceBoundary(ch))
    If vPos(ch) < boundary Then Exit Sub

    If vLoopSwapPending(ch) And HasSampleData(vNextData(ch)) Then
        vData(ch) = vNextData(ch)
        vLen(ch) = SampleDataLength(vData(ch))
        vLoop(ch) = vNextLoop(ch)
        vRepStart(ch) = vNextRepStart(ch)
        vRepEnd(ch) = vNextRepEnd(ch)
        If vLoop(ch) Then
            vPlayEnd(ch) = vRepEnd(ch)
            vPos(ch) = CDbl(vRepStart(ch))
        Else
            vPlayEnd(ch) = vLen(ch)
            vPos(ch) = 0#
        End If
        vLoopSwapPending(ch) = False
    ElseIf vLoop(ch) And vRepEnd(ch) > vRepStart(ch) Then
        Dim size As Double, over As Double
        size = CDbl(vRepEnd(ch) - vRepStart(ch))
        over = vPos(ch) - boundary
        over = over - Int(over / size) * size
        vPos(ch) = CDbl(vRepStart(ch)) + over
        vPlayEnd(ch) = vRepEnd(ch)
    Else
        vActive(ch) = False
    End If
End Sub

Private Function MixFrame(ByVal tick As Long) As Double
    Dim ch As Long
    Dim acc As Double
    Dim period As Double, level As Double, sampleValue As Double
    Dim idx As Long, arpDelta As Long, vibOffset As Double, trem As Double
    Dim frac As Double, vibPhase As Long, tremPhase As Long
    Dim limit As Long

    For ch = 0 To CHANNEL_COUNT - 1
        If vActive(ch) Then
            ' PT2 rewrites the loop pointer at tick 0. When the old current
            ' block ends during a delay, Paula starts looping the new sample.
            ApplyLoopPointer ch
            If Not vActive(ch) Then GoTo NextVoice

            If vCutTick(ch) >= 0 And tick >= vCutTick(ch) Then vVol(ch) = 0!

            period = vPeriod(ch)
            arpDelta = 0
            If vArpUp(ch) <> 0 Or vArpDown(ch) <> 0 Then
                Select Case tick Mod 3
                    Case 1
                        arpDelta = vArpUp(ch)
                    Case 2
                        arpDelta = vArpDown(ch)
                End Select
            End If
            If arpDelta <> 0 Then period = period / (2# ^ (CDbl(arpDelta) / 12#))

            ' PT2 skips vibrato on tick 0. Its unsigned table delta is scaled
            ' by depth / 128 and signed by the phase's high bit. The stored
            ' phase is one advance ahead, so read the previous phase.
            If vVibActive(ch) And vVibDepth(ch) <> 0 And tick > 0 Then
                vibPhase = (vVibPos(ch) - 4 * vVibSpeed(ch)) Mod WAVE_PHASE_STEPS
                If vibPhase < 0 Then vibPhase = vibPhase + WAVE_PHASE_STEPS
                vibOffset = Fix(CDbl(WaveValue(vibPhase, vVibWave(ch))) * CDbl(vVibDepth(ch)) / 128#)
                period = period + vibOffset
                If period < 1# Then period = 1#
            End If

            If period <= 0# Then
                vActive(ch) = False
                GoTo NextVoice
            End If

            level = CDbl(vVol(ch))
            If vRamp(ch) > 0 Then
                Dim rampLength As Double
                rampLength = RAMP_TICKS * mFramesPerTick
                If rampLength < 1# Then rampLength = 1#
                level = level * MinDbl(1#, CDbl(vRamp(ch)) / rampLength)
                vRamp(ch) = vRamp(ch) - 1
            End If

            If vTremActive(ch) And vTremDepth(ch) <> 0 And tick > 0 Then
                tremPhase = (vTremPos(ch) - 4 * vTremSpeed(ch)) Mod WAVE_PHASE_STEPS
                If tremPhase < 0 Then tremPhase = tremPhase + WAVE_PHASE_STEPS
                trem = CDbl(WaveValue(tremPhase, vTremWave(ch), vVibPos(ch))) * CDbl(vTremDepth(ch)) / (64# * 64#)
                level = Clamp01(level + trem)
            End If

            limit = VoiceBoundary(ch)
            If vLen(ch) < limit Then limit = vLen(ch)
            If vLen(ch) > 0 And Not vLoop(ch) And vPos(ch) >= CDbl(limit) Then
                vActive(ch) = False
                GoTo NextVoice
            End If

            idx = CLng(Int(vPos(ch)))
            frac = vPos(ch) - CDbl(idx)
            sampleValue = SampleAt(ch, idx) * (1# - frac) + SampleAt(ch, idx + 1) * frac
            acc = acc + sampleValue * level
            vPos(ch) = vPos(ch) + AMIGA_CLOCK / (period * 2# * CDbl(mRate))
        End If
NextVoice:
    Next ch

    MixFrame = acc / CDbl(CHANNEL_COUNT)
End Function

Private Sub ApplyTickEffects(ByVal ch As Long)
    Dim newVol As Double
    If vSlideUp(ch) <> 0 Or vSlideDown(ch) <> 0 Then
        newVol = CDbl(vVol(ch)) + CDbl(vSlideUp(ch) - vSlideDown(ch)) / 64#
        vVol(ch) = CSng(Clamp01(newVol))
    End If

    ' PT2 clamps 1xx/2xx to the lowest/highest period in its table.
    If vPortUp(ch) <> 0 Then vPeriod(ch) = MaxDbl(113#, vPeriod(ch) - CDbl(vPortUp(ch)))
    If vPortDown(ch) <> 0 Then vPeriod(ch) = MinDbl(856#, vPeriod(ch) + CDbl(vPortDown(ch)))

    If vPortActive(ch) And vPortSpeed(ch) <> 0 And vTarget(ch) > 0# Then
        If vPortDir(ch) > 0 Then
            vPeriod(ch) = vPeriod(ch) - CDbl(vPortSpeed(ch))
            If vPeriod(ch) <= vTarget(ch) Then
                vPeriod(ch) = vTarget(ch)
                vTarget(ch) = 0#
            End If
        Else
            vPeriod(ch) = vPeriod(ch) + CDbl(vPortSpeed(ch))
            If vPeriod(ch) >= vTarget(ch) Then
                vPeriod(ch) = vTarget(ch)
                vTarget(ch) = 0#
            End If
        End If
    End If

    ' The row command controls whether the oscillator is active. Effect memory
    ' keeps speed/depth, but an inactive LFO must not advance its phase.
    If vVibActive(ch) Then vVibPos(ch) = (vVibPos(ch) + 4 * vVibSpeed(ch)) Mod WAVE_PHASE_STEPS
    If vTremActive(ch) Then vTremPos(ch) = (vTremPos(ch) + 4 * vTremSpeed(ch)) Mod WAVE_PHASE_STEPS
End Sub

Private Function WaveValue(ByVal position As Long, ByVal waveform As Long, Optional ByVal signPosition As Long = -1) As Long
    Dim phase As Long, index As Long, signPhase As Long, magnitude As Long
    phase = position Mod WAVE_PHASE_STEPS
    If phase < 0 Then phase = phase + WAVE_PHASE_STEPS
    index = (phase \ 4) And (WAVE_TABLE_STEPS - 1)

    ' PT2's tremolo ramp takes its magnitude from the tremolo phase but uses
    ' the vibrato phase to choose which half of the ramp to read.
    signPhase = signPosition
    If signPhase < 0 Then
        signPhase = phase
    Else
        signPhase = signPhase Mod WAVE_PHASE_STEPS
        If signPhase < 0 Then signPhase = signPhase + WAVE_PHASE_STEPS
    End If

    waveform = waveform And &H3
    If waveform = 1 Then
        If signPhase >= 128 Then
            magnitude = 255 - (index * 8)
        Else
            magnitude = index * 8
        End If
    ElseIf waveform >= 2 Then
        magnitude = 255
    Else
        magnitude = mWave(index)
    End If

    If phase >= 128 Then
        WaveValue = -magnitude
    Else
        WaveValue = magnitude
    End If
End Function

Private Function SampleAt(ByVal ch As Long, ByVal index As Long) As Double
    Dim dataBytes As Variant
    Dim upper As Long, idx As Long, rawByte As Long, boundary As Long, limit As Long
    dataBytes = vData(ch)

    If (VarType(dataBytes) And vbArray) = 0 Then
        vActive(ch) = False
        Exit Function
    End If

    upper = UBound(dataBytes)
    boundary = VoiceBoundary(ch)
    idx = index
    If vLoop(ch) And vRepEnd(ch) > vRepStart(ch) And idx >= boundary Then
        Dim size As Long
        size = vRepEnd(ch) - vRepStart(ch)
        idx = vRepStart(ch) + ((idx - boundary) Mod size)
    Else
        limit = boundary
        If upper + 1 < limit Then limit = upper + 1
        If idx < 0 Then idx = 0
        If idx > limit - 1 Then idx = limit - 1
    End If

    If idx >= 0 And idx <= upper Then
        rawByte = CLng(dataBytes(idx))
        If rawByte >= 128 Then rawByte = rawByte - 256
        SampleAt = CDbl(rawByte) / 128#
    End If
End Function

Private Function Clamp01(ByVal value As Double) As Double
    If value < 0# Then
        Clamp01 = 0#
    ElseIf value > 1# Then
        Clamp01 = 1#
    Else
        Clamp01 = value
    End If
End Function

Private Function MinDbl(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then MinDbl = a Else MinDbl = b
End Function

Private Function MaxDbl(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxDbl = a Else MaxDbl = b
End Function

' ---------------------------------------------------------------------------
' WAV output
' ---------------------------------------------------------------------------

Private Sub WriteWav(ByVal wavPath As String, ByRef mix() As Single, ByVal frameCount As Long, ByVal rate As Long)
    Dim ff As Integer
    ff = FreeFile
    If Len(Dir$(wavPath)) > 0 Then Kill wavPath
    Open wavPath For Binary As #ff

    Dim four As String * 4
    Dim riffSize As Long, fmtSize As Long, audioBytes As Long, byteRate As Long
    Dim formatTag As Integer, channelCount As Integer, blockAlign As Integer, bitsPerSample As Integer

    audioBytes = frameCount * 2
    byteRate = rate * 2
    fmtSize = 16
    riffSize = 36 + audioBytes
    formatTag = 1
    channelCount = 1
    blockAlign = 2
    bitsPerSample = 16

    four = "RIFF": Put #ff, , four
    Put #ff, , riffSize
    four = "WAVE": Put #ff, , four
    four = "fmt ": Put #ff, , four
    Put #ff, , fmtSize
    Put #ff, , formatTag          ' PCM
    Put #ff, , channelCount       ' mono
    Put #ff, , rate
    Put #ff, , byteRate
    Put #ff, , blockAlign
    Put #ff, , bitsPerSample
    four = "data": Put #ff, , four
    Put #ff, , audioBytes

    Dim pcmBuffer(0 To 8191) As Integer
    Dim buffered As Long
    Dim f As Long
    Dim sampleValue As Double
    buffered = 0

    For f = 0 To frameCount - 1
        sampleValue = CDbl(mix(f))
        If sampleValue > 1# Then sampleValue = 1#
        If sampleValue < -1# Then sampleValue = -1#
        pcmBuffer(buffered) = CInt(sampleValue * 32767#)
        buffered = buffered + 1
        If buffered > UBound(pcmBuffer) Then
            Put #ff, , pcmBuffer
            buffered = 0
        End If
    Next f

    If buffered > 0 Then
        Dim tail() As Integer
        ReDim tail(0 To buffered - 1)
        Dim i As Long
        For i = 0 To buffered - 1
            tail(i) = pcmBuffer(i)
        Next i
        Put #ff, , tail
    End If

    Close #ff
End Sub
