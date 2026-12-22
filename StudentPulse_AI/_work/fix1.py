p = 'build.js'
s = open(p, encoding='utf-8').read()


def rep(a, b):
    global s
    assert a in s, a[:80]
    s = s.replace(a, b, 1)


# master logo text + left-aligned title
rep("{ text: { text: [{ text: 'Student', options: { color: C.text } }, { text: 'Pulse', options: { color: C.cy } }, { text: ' AI', options: { color: C.text } }], options: { x: 0.78,",
    "{ text: { text: 'StudentPulse AI', options: { color: C.text, x: 0.78,")
rep("fontFace: H, fontSize: 25, italic: true, color: C.text, margin: 0, valign: 'middle' }",
    "fontFace: H, fontSize: 25, italic: true, color: C.text, margin: 0, valign: 'middle', align: 'left' }")
rep("fontFace: B, fontSize: 11, color: C.muted, margin: 0, valign: 'top' }",
    "fontFace: B, fontSize: 11, color: C.muted, margin: 0, valign: 'top', align: 'left' }")
# slide 1
rep("1.25, 0.82, 4.3, 0.85, { fontFace: H, fontSize: 40,", "1.25, 0.84, 4.0, 0.8, { fontFace: H, fontSize: 31,")
rep("1.27, 1.68, 4.15, 0.32, { a: 2, label: 'tag', size: 10.5 }", "1.27, 1.68, 3.95, 0.32, { a: 2, label: 'tag', size: 9.5 }")
rep("img('3d_hero.png', 4.55, 1.55, 2.55, ar('hero', 2.55)", "img('3d_hero.png', 4.8, 1.68, 2.35, ar('hero', 2.35)")
rep("line(6.55, 4.38, 6.55, 5.2, { color: C.border, a: 9 });", "line(6.6, 4.38, 6.6, 5.2, { color: C.border, a: 9 });")
rep("await chip(6.7, 4.42, 0.42, 'FaBookOpen' in fa ? 'FaBookOpen' : 'FaFileAlt', { a: 10, label: 'courseic' });\n", "")
rep("await pill('Course', 7.22, 4.32, 0.8, 0.26,", "await pill('Course', 6.78, 4.32, 0.8, 0.26,")
rep("T('AI Fundamentals &\\nPython Programming', 7.22, 4.66, 1.2, 0.5, { fontSize: 10,",
    "T('AI Fundamentals &\\nPython Programming', 6.78, 4.66, 1.55, 0.5, { fontSize: 10,")
# slide 2 tags
rep("T(d, 4.28, y + 0.33, 4.2, 0.32,", "T(d, 4.28, y + 0.33, 4.05, 0.32,")
rep("await pill(tag, 8.5, y + 0.2, 0.98, 0.26,", "await pill(tag, 8.4, y + 0.2, 1.1, 0.26,")
# slide 3 flow pills
rep("""  for (let i = 0; i < 4; i++) {
    await pill(flow[i], 0.4 + i * 1.08, 1.9, 0.9, 0.28, { a: 2, label: 'fl' + i, fill: i === 3 ? C.ind : C.raised, color: i === 3 ? 'FFFFFF' : C.cy, size: 9.5 });
    if (i < 3) arrow(1.31 + i * 1.08, 2.04, 1.47 + i * 1.08, 2.04, { a: 2, label: 'fa' + i, width: 1.25 });
  }""", """  const fws = [0.82, 0.75, 0.98, 1.12]; let fx = 0.4;
  for (let i = 0; i < 4; i++) {
    await pill(flow[i], fx, 1.9, fws[i], 0.28, { a: 2, label: 'fl' + i, fill: i === 3 ? C.ind : C.raised, color: i === 3 ? 'FFFFFF' : C.cy, size: 9.5 });
    if (i < 3) arrow(fx + fws[i] + 0.02, 2.04, fx + fws[i] + 0.16, 2.04, { a: 2, label: 'fa' + i, width: 1.25 });
    fx += fws[i] + 0.18;
  }""")
# slide 4
rep("'Smart Profile (resume + GitHub import)'", "'Smart Profile from resume + GitHub'")
rep("{ text: 'Students  |  Mentors & Faculty  |  Placement Officers  |  College Admins' }], 1.0, 4.78, 5.3, 0.5, { fontSize: 10.5,",
    "{ text: 'Students | Mentors | Placement Officers | Admins' }], 1.0, 4.78, 4.9, 0.5, { fontSize: 10,")
rep("await pill('StudentPulse AI = A Career Coach for Every Student', 6.25, 4.84, 3.25, 0.38,",
    "await pill('StudentPulse AI = A Career Coach for Every Student', 5.95, 4.84, 3.55, 0.38,")
# slide 5
rep("'Smart profile with resume & GitHub import'", "'Profile import from resume & GitHub'")
rep("['FaUserPlus', 'Build Profile', 'Upload resume, add\\nmarks & skills'], ['FaBullseye', 'Choose Role', 'e.g. Data Analyst,\\nSoftware Engineer'], ['FaTachometerAlt', 'Get Score', 'Score + skill gaps\\nexplained by AI'], ['FaTasks', 'Follow Plan', 'Courses, practice\\nand projects'], ['FaChartLine', 'Track & Improve', 'Score updates as\\ntasks finish']",
    "['FaUserPlus', 'Build Profile', 'Resume, marks\\nand skills'], ['FaBullseye', 'Choose Role', 'e.g. Data\\nAnalyst, SDE'], ['FaTachometerAlt', 'Get Score', 'Score + gaps\\nexplained by AI'], ['FaTasks', 'Follow Plan', 'Courses and\\npractice tasks'], ['FaChartLine', 'Track Progress', 'Score rises as\\ntasks finish']")
# slide 6 loop label
rep("  T('loop', 9.62, 3.0, 0.4, 0.2, { fontSize: 9, color: C.cy, align: 'center', a: 11, label: 'lpt', rotate: 270 });\n", "")
# slide 8
rep("T(ln + '\\nLayer', 0.55, y,", "T(ln + '\\nLayer', 0.55, y,")
rep("['AI Layer', 'FaBrain',", "['AI', 'FaBrain',")
rep("['Data Layer', 'FaDatabase',", "['Data', 'FaDatabase',")
rep("{ text: ' = Σ (weight × sub-score)' }], 0.6, 4.58, 3.1, 0.72, { fontFace: H, italic: true, fontSize: 13,",
    "{ text: '\\n= Σ (weight × sub-score)' }], 0.6, 4.58, 3.1, 0.72, { fontFace: H, italic: true, fontSize: 12,")
# slide 9 language pills + spacing
rep("    T(d, x + 0.1, 3.22, 1.22, 1.0, { fontSize: 9.5, color: 'D5DCEA', align: 'center', a: 2 + i, label: 'fwt' + i });",
    "    T(d, x + 0.1, 3.22, 1.22, 0.7, { fontSize: 9.5, color: 'D5DCEA', align: 'center', a: 2 + i, label: 'fwt' + i });\n"
    "    await pill(['TypeScript', 'CSS + WebGL', 'Python', 'SQL', 'Python', 'CI/CD'][i], x + 0.21, 3.95, 1.0, 0.26, { a: 2 + i, label: 'fwl' + i, fill: C.raised, color: C.cy, size: 9 });")
rep("const x = 2.45 + i * 1.8;\n    S.addImage({ data: await icon(why[i][0], C.cy), x, y: 4.76, w: 0.3, h: 0.3,",
    "const x = 2.4 + i * 1.8;\n    S.addImage({ data: await icon(why[i][0], C.cy), x, y: 4.78, w: 0.26, h: 0.26,")
rep("T(why[i][1], x + 0.38, 4.66, 1.4, 0.5, { fontFace: SB, fontSize: 10.5,", "T(why[i][1], x + 0.33, 4.66, 1.42, 0.5, { fontFace: SB, fontSize: 10,")
# slide 12
rep("'2  Onboarding: Resume Upload'", "'2  Resume Upload'")
# slide 13
rep("const ms = [[5.15, 3.55], [6.25, 3.15], [7.35, 2.7], [8.45, 2.2]];", "const ms = [[5.05, 3.45], [6.2, 3.0], [7.35, 2.55], [8.5, 2.1]];")
rep("img('3d_rocket.png', 8.75, 1.65, 0.62, 0.62 * 781 / 566,", "img('3d_rocket.png', 8.98, 1.55, 0.55, 0.55 * 781 / 566,")
rep("['FaMicrophone', 'AI Mock Interviews', 'Voice + text,\\nrubric scoring'], ['FaChartBar', 'Full TPO Analytics', 'Heatmaps and drive\\nshortlister'], ['FaBrain', 'ML Risk Prediction', 'Trained model +\\nHindi support']",
    "['FaMicrophone', 'Mock Interviews', 'AI voice + text,\\nrubric scoring'], ['FaChartBar', 'TPO Analytics', 'Heatmaps and\\ndrive shortlister'], ['FaBrain', 'ML Risk Model', 'Trained model +\\nHindi support']")
rep("T(rm[i][1], x - 0.33, y + 0.47, 1.08, 0.24,", "T(rm[i][1], x - 0.4, y + 0.47, 1.22, 0.24,")
rep("T(rm[i][2], x - 0.33, y + 0.69, 1.08, 0.4,", "T(rm[i][2], x - 0.4, y + 0.69, 1.22, 0.4,")
rep("await pill('Key Takeaway', 0.55, 4.82, 1.4, 0.36,", "await pill('Key Takeaway', 0.55, 4.82, 1.6, 0.36,")
rep("by ESE.' }], 2.1, 4.7, 7.3, 0.6,", "by ESE.' }], 2.3, 4.7, 7.2, 0.6,")
open(p, 'w', encoding='utf-8').write(s)
print('ok')
