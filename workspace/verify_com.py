# -*- coding: utf-8 -*-
"""COM verification of the final animated deck."""

import os
import sys

import win32com.client as win32

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FINAL = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else os.path.join(
    ROOT, "output", "telkom_university_computer_engineering.pptx"))

app = win32.DispatchEx("PowerPoint.Application")
app.Visible = True
pres = None
try:
    pres = app.Presentations.Open(FINAL, False, False, True)
    print("slides:", pres.Slides.Count)
    for i in range(1, pres.Slides.Count + 1):
        s = pres.Slides(i)
        tr = s.SlideShowTransition
        print("\n--- slide %d: MainSequence.Count=%d  EntryEffect=%s  Duration=%s  AdvanceOnClick=%s" % (
            i, s.TimeLine.MainSequence.Count, tr.EntryEffect,
            getattr(tr, "Duration", "n/a"), tr.AdvanceOnClick))
        seq = s.TimeLine.MainSequence
        for j in range(1, seq.Count + 1):
            e = seq(j)
            try:
                name = e.Shape.Name
            except Exception:
                name = "?"
            try:
                dur = e.Timing.Duration
            except Exception:
                dur = None
            try:
                delay = e.Timing.TriggerDelayTime
            except Exception:
                delay = None
            line = "   %2d) %-14s effectType=%s trigger=%s dur=%s delay=%s" % (
                j, name, e.EffectType, e.Timing.TriggerType, dur, delay)
            print(line)
            try:
                if e.Behaviors.Count:
                    for k in range(1, e.Behaviors.Count + 1):
                        b = e.Behaviors(k)
                        try:
                            print("        behavior %d type=%s path=%r" % (
                                k, b.Type, b.MotionEffect.Path))
                        except Exception as ex:
                            print("        behavior %d type=%s (%s)" % (k, b.Type, ex))
            except Exception as ex:
                print("        no behaviors", ex)
finally:
    if pres is not None:
        pres.Close()
    app.Quit()
