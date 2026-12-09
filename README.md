<h1>zpe.lib.docx</h1>

<p>
  This is the official DOCX plugin for ZPE.
</p>

<p>
  The plugin provides support for creating, reading and modifying .docx files directly from ZPE.
</p>

<h2>Installation</h2>

<p>
  Install the matching native library in ZPE's native-plugins folder and restart ZPE.
</p>

<p>
  For ZPEX, build the native plugin with <code>./build-native-generic.sh</code>, then place
  <strong>zpe.lib.docx.dylib</strong> (macOS), <strong>zpe.lib.docx.so</strong> (Linux),
  or <strong>zpe.lib.docx.dll</strong> (Windows) in ZPE's <strong>native-plugins</strong> folder.
  ZPE and ZPEX then use the same import statement shown below.
</p>

<p>
  Every push builds the native ZPEX plugin for macOS ARM64, Windows x64 and
  Linux x64 with GitHub Actions. The resulting platform libraries are available
  as workflow artifacts.
</p>

<p>
  Native plugins are built through the shared ZPE generic native-plugin SDK.
</p>

<p>
  You can also download with the ZULE Package Manager by using:
</p>
<p>
  <code>zpe --zule install zpe.lib.docx</code>
</p>

<h2>Documentation</h2>

<p>
  Full documentation, examples and API reference are available here:
</p>

<p>
  <a href="https://www.jamiebalfour.scot/projects/zpe/documentation/plugins/zpe.lib.docx/" target="_blank">
    View the complete documentation
  </a>
</p>

<h2>Example</h2>

<pre>

import "zpe.lib.docx"

$document = new docx()
$document->new_file()

$document->add_heading("My Document", 1)
$document->add_paragraph("Hello from ZPE!")
$document->set_paragraph_alignment(0, "CENTER")

$table = $document->add_table(2, 2)
$table->set_cell(0, 0, "Name")
$table->set_cell(0, 1, "Value")
$table->set_cell(1, 0, "Example")
$table->set_cell(1, 1, "42")

$document->save("output.docx")
$document->close()
</pre>

<h2>Additional methods</h2>

<p>
  A document also provides <code>get_paragraphs()</code>, <code>get_text()</code>,
  <code>set_paragraph_alignment(index, alignment)</code>,
  <code>set_paragraph_bold(index, bold)</code>, and
  <code>add_table(rows, columns)</code>. Tables provide
  <code>set_cell(row, column, text)</code> and
  <code>get_cell(row, column)</code>.
</p>

<h2>Notes</h2>

<ul>
  <li>This plugin supports .docx files only.</li>
  <li>Requires Apache POI (bundled within the plugin).</li>
  <li>The native build requires GraalVM and the dependencies downloaded by <code>download-native-dependencies.sh</code>.</li>
</ul>
