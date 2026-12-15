# add_booklet.py - Add booklet generation to server.js export route
# Run on server: python3 add_booklet.py

with open("/root/workspace/ai-agents/server.js", "r") as f:
    c = f.read()

# 1. Add booklet content generation + fill_booklet call in export route
# After thesis_gen.py, before res.json
old = """    execSync('python3 ' + join(__dirname, 'report', 'thesis_gen.py') + ' ' + configPath, { timeout: 60000 });

    res.json({ success: true, download_url: '/output/paper_' + stamp + '.docx' });"""

new = """    execSync('python3 ' + join(__dirname, 'report', 'thesis_gen.py') + ' ' + configPath, { timeout: 60000 });

    // Generate booklet (task book + opening report + review form)
    let bookletUrl = '';
    try {
      // Extract chapters for main_content
      const chapters = (paper.sections || []).map(function(s) { return s.heading || ''; }).filter(Boolean);
      // Generate booklet content via AI
      const bookletPrompt = [
        { role: 'system', content: 'You are a thesis writing assistant. Output ONLY valid JSON, no markdown, no explanation.' },
        { role: 'user', content: 'Generate content for a graduation thesis task book and opening report. Output this exact JSON structure:\n{"research_goal":"300 chars about research objectives","research_method":"300 chars about methods","main_content":["Chapter 1 summary","Chapter 2 summary","Chapter 3 summary","Chapter 4 summary"],"argument":{"goal":"purpose of research","significance":"research significance","content":"basic research content","focus":"research focus","difficulty":"research difficulties","method":"research methods"},"design_plan":"400 chars about design approach"}\n\nPaper title: ' + (paper.title || '') + '\nAbstract: ' + (paper.abstract || '').slice(0, 300) + '\nChapters: ' + chapters.join('; ') }
      ];
      const bookletText = await callAI(bookletPrompt, 3500, 0.7);
      // Parse JSON from response
      const jsonMatch = bookletText.match(/\{[\\s\\S]*\}/);
      if (jsonMatch) {
        const bc = JSON.parse(jsonMatch[0]);
        // Build booklet config
        const bCfg = {
          title: paper.title || '',
          research_goal: bc.research_goal || '',
          research_method: bc.research_method || '',
          main_content: bc.main_content || chapters.slice(0, 4),
          references: paper.references || [],
          argument: bc.argument || {},
          design_plan: bc.design_plan || '',
          abstract_text: paper.abstract || ''
        };
        const bCfgPath = join(OUTPUT_DIR, 'booklet_cfg_' + stamp + '.json');
        writeFileSync(bCfgPath, JSON.stringify(bCfg, null, 2), 'utf-8');
        const bookletPath = execSync('python3 ' + join(__dirname, 'report', 'fill_booklet.py') + ' ' + bCfgPath, { timeout: 30000, encoding: 'utf-8' }).trim();
        if (bookletPath && existsSync(bookletPath)) {
          bookletUrl = '/output/' + bookletPath.split('/').pop();
        }
      }
    } catch(e) { console.error('Booklet failed: ' + e.message); }

    res.json({ success: true, download_url: '/output/paper_' + stamp + '.docx', booklet_url: bookletUrl || undefined });"""

count = c.count(old)
print("old count:", count)
if count == 1:
    c = c.replace(old, new)
    print("Replaced")
else:
    print("UNEXPECTED count:", count)

# 2. Also add booklet to batch-generate route
# Find batch thesis_gen.py call
old_batch = "      execSync('python3 ' + join(__dirname, 'report', 'thesis_gen.py') + ' ' + JSON.stringify(cfgPath), { timeout: 30000 });"

new_batch = """      execSync('python3 ' + join(__dirname, 'report', 'thesis_gen.py') + ' ' + JSON.stringify(cfgPath), { timeout: 30000 });

      // Generate booklet for this paper
      let bookletUrl = '';
      try {
        const chapters = (paper.sections || []).map(function(s) { return s.heading || ''; }).filter(Boolean);
        const bCfg = {
          title: paper.title || title,
          research_goal: '',
          research_method: '',
          main_content: chapters.slice(0, 4),
          references: paper.references || [],
          argument: { goal: '', significance: '', content: chapters.slice(0,3).join('; '), focus: '', difficulty: '', method: '' },
          design_plan: '',
          abstract_text: paper.abstract || abstract
        };
        const bCfgPath = join(OUTPUT_DIR, 'booklet_cfg_' + ts + '.json');
        writeFileSync(bCfgPath, JSON.stringify(bCfg, null, 2), 'utf-8');
        const bookletPath = execSync('python3 ' + join(__dirname, 'report', 'fill_booklet.py') + ' ' + bCfgPath, { timeout: 30000, encoding: 'utf-8' }).trim();
        if (bookletPath && existsSync(bookletPath)) {
          bookletUrl = '/output/' + bookletPath.split('/').pop();
        }
      } catch(e) {}

      // Pass booklet URL to results
      if (bookletUrl) generatedFiles.push(bookletUrl);"""

if c.count(old_batch) >= 1:
    c = c.replace(old_batch, new_batch)
    print("Batch route updated")
else:
    print("Batch not found")

with open("/root/workspace/ai-agents/server.js", "w") as f:
    f.write(c)
print("DONE:", len(c), "chars")
