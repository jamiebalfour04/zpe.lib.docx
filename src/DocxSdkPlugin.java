import jamiebalfour.zpe.plugin.*;
import org.apache.poi.xwpf.usermodel.ParagraphAlignment;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFTable;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.concurrent.ConcurrentHashMap;
import java.util.concurrent.atomic.AtomicLong;

/**
 * DOCX implementation using ZPE's host-neutral plugin SDK.
 *
 * <p>This class contains only the plugin's Java functionality. The shared ZPE
 * builder supplies the GraalVM adapter and the platform-neutral native ABI;
 * this class does not contain C-entry points or native-memory code.</p>
 */
public final class DocxSdkPlugin implements NativePlugin {
  /**
   * Generates opaque handles for DOCX objects returned to the host.
   */
  private static final AtomicLong NEXT = new AtomicLong(1);

  /**
   * Keeps the Java document state behind the opaque handles.
   */
  private static final Map<Long, Object> STATES = new ConcurrentHashMap<>();

  /**
   * Describes the public YASS-facing API. The host uses this metadata to know
   * which object can be constructed and which methods it supports.
   */
  private static final PluginDescriptor DESCRIPTOR = PluginDescriptor.builder("libDOCX", "1.2").capabilities(PluginInfo.OBJECTS).object(new PluginDescriptor.ObjectType("docx", List.of(), List.of(), List.of(new PluginDescriptor.Method("new_file", List.of(), "boolean"), new PluginDescriptor.Method("open", List.of(new PluginDescriptor.Parameter("path", "string", false)), "boolean"), new PluginDescriptor.Method("save", List.of(new PluginDescriptor.Parameter("path", "string", false)), "boolean"), new PluginDescriptor.Method("close", List.of(), "boolean"), new PluginDescriptor.Method("is_open", List.of(), "boolean"), new PluginDescriptor.Method("add_paragraph", List.of(new PluginDescriptor.Parameter("text", "string", false)), "number"), new PluginDescriptor.Method("add_heading", List.of(new PluginDescriptor.Parameter("text", "string", false), new PluginDescriptor.Parameter("level", "number", false)), "number"), new PluginDescriptor.Method("get_paragraphs", List.of(), "list"), new PluginDescriptor.Method("get_text", List.of(), "string"), new PluginDescriptor.Method("set_paragraph_alignment", List.of(new PluginDescriptor.Parameter("index", "number", false), new PluginDescriptor.Parameter("alignment", "string", false)), "boolean"), new PluginDescriptor.Method("set_paragraph_bold", List.of(new PluginDescriptor.Parameter("index", "number", false), new PluginDescriptor.Parameter("bold", "boolean", false)), "boolean"), new PluginDescriptor.Method("add_table", List.of(new PluginDescriptor.Parameter("rows", "number", false), new PluginDescriptor.Parameter("columns", "number", false)), "object"), new PluginDescriptor.Method("replace_all", List.of(new PluginDescriptor.Parameter("find", "string", false), new PluginDescriptor.Parameter("replace", "string", false)), "number")))).object(new PluginDescriptor.ObjectType("docx_table", List.of(), List.of(), List.of(new PluginDescriptor.Method("set_cell", List.of(new PluginDescriptor.Parameter("row", "number", false), new PluginDescriptor.Parameter("column", "number", false), new PluginDescriptor.Parameter("text", "string", false)), "boolean"), new PluginDescriptor.Method("get_cell", List.of(new PluginDescriptor.Parameter("row", "number", false), new PluginDescriptor.Parameter("column", "number", false)), "string")))).build();

  /**
   * Reads a string argument from an SDK value.
   */
  private static String string(List<Value> values, int index) {
    return (String) values.get(index).value();
  }

  /**
   * Reads a numeric argument from an SDK value.
   */
  private static double number(List<Value> values, int index) {
    return ((Number) values.get(index).value()).doubleValue();
  }

  /**
   * Reads a boolean argument from an SDK value.
   */
  private static boolean bool(List<Value> values, int index) {
    return (Boolean) values.get(index).value();
  }

  /**
   * Returns a valid paragraph or throws a descriptive error.
   */
  private static XWPFParagraph paragraph(State state, int index) {
    state.open();
    if (index < 0 || index >= state.document.getParagraphs().size()) {
      throw new IndexOutOfBoundsException("DOCX paragraph index is out of range: " + index);
    }
    return state.document.getParagraphs().get(index);
  }

  /**
   * Replaces text in every DOCX run and returns the number of matches.
   */
  private static int replace(State state, String find, String replacement) {
    state.open();
    int count = 0;
    if (find.isEmpty()) {
      return 0;
    }
    for (XWPFParagraph paragraph : state.document.getParagraphs()) {
      for (org.apache.poi.xwpf.usermodel.XWPFRun run : paragraph.getRuns()) {
        String text = run.getText(0);
        if (text == null) {
          continue;
        }
        int at = text.indexOf(find);
        while (at >= 0) {
          count++;
          at = text.indexOf(find, at + find.length());
        }
        if (count > 0) {
          run.setText(text.replace(find, replacement), 0);
        }
      }
    }
    return count;
  }

  /**
   * Dispatches operations on the table object returned by add_table().
   */
  private static Value tableMethod(TableState state, String method, List<Value> arguments) {
    int row = (int) number(arguments, 0);
    int column = (int) number(arguments, 1);
    if (row < 0 || row >= state.table.getNumberOfRows()) {
      throw new IndexOutOfBoundsException("DOCX table row is out of range: " + row);
    }
    if (column < 0 || column >= state.table.getRow(row).getTableCells().size()) {
      throw new IndexOutOfBoundsException("DOCX table column is out of range: " + column);
    }
    if ("set_cell".equals(method)) {
      state.table.getRow(row).getCell(column).setText(string(arguments, 2));
      return Value.bool(true);
    }
    if ("get_cell".equals(method)) {
      return Value.string(state.table.getRow(row).getCell(column).getText());
    }
    throw new IllegalArgumentException("Unknown DOCX table method: " + method);
  }

  @Override
  public PluginInfo info() {
    // This is general plugin metadata; the detailed object API is in descriptor().
    return new PluginInfo("libDOCX", "1.2", "", PluginInfo.OBJECTS);
  }

  @Override
  public PluginDescriptor descriptor() {
    // The generated native adapter publishes this descriptor through the ABI.
    return DESCRIPTOR;
  }

  @Override
  public Value construct(String type, List<Value> arguments) {
    // Construction creates an opaque handle. The host never receives the
    // XWPFDocument reference directly; it only receives this ObjectHandle.
    if (!"docx".equals(type)) {
      throw new IllegalArgumentException("Unknown DOCX object: " + type);
    }
    long handle = NEXT.getAndIncrement();
    STATES.put(handle, new State());
    return Value.object(new ObjectHandle(handle));
  }

  @Override
  public Value method(ObjectHandle object, String type, String method, List<Value> arguments) throws Exception {
    // Resolve the opaque handle back to Java state, then dispatch the method
    // named by the host. Value objects carry all arguments and return values
    // across the shared SDK boundary.
    Object raw = STATES.get(object.value());
    if (raw == null) {
      throw new IllegalStateException("Unknown DOCX handle");
    }
    if ("docx_table".equals(type)) {
      return tableMethod((TableState) raw, method, arguments);
    }
    State state = (State) raw;
    switch (method) {
      case "new_file":
        // Replace any existing document with a new empty document.
        state.close();
        state.document = new XWPFDocument();
        return Value.bool(true);
      case "open":
        // Apache POI reads the DOCX package from the requested path.
        state.close();
        try (FileInputStream input = new FileInputStream(string(arguments, 0))) {
          state.document = new XWPFDocument(input);
        }
        return Value.bool(true);
      case "save":
        // Write the current POI document to the requested path.
        state.open();
        try (FileOutputStream output = new FileOutputStream(string(arguments, 0))) {
          state.document.write(output);
        }
        return Value.bool(true);
      case "close":
        // Release Apache POI resources while keeping the plugin handle valid.
        state.close();
        return Value.bool(true);
      case "is_open":
        // A handle may exist even when it currently has no open document.
        return Value.bool(state.document != null);
      case "get_paragraphs":
        // Return paragraph text as a YASS list. Formatting is intentionally
        // kept separate from this text-only view.
        state.open();
        List<Value> paragraphs = new ArrayList<>();
        for (XWPFParagraph item : state.document.getParagraphs()) {
          paragraphs.add(Value.string(item.getText()));
        }
        return Value.list(paragraphs);
      case "get_text":
        // Flatten the document's paragraphs into a convenient plain-text view.
        state.open();
        StringBuilder text = new StringBuilder();
        for (XWPFParagraph item : state.document.getParagraphs()) {
          if (text.length() > 0) {
            text.append('\n');
          }
          text.append(item.getText());
        }
        return Value.string(text.toString());
      case "set_paragraph_alignment":
        // Alignment names use Apache POI's enum names, e.g. LEFT or CENTER.
        paragraph(state, (int) number(arguments, 0)).setAlignment(ParagraphAlignment.valueOf(string(arguments, 1).trim().toUpperCase()));
        return Value.bool(true);
      case "set_paragraph_bold":
        // Apply bold to every run in the selected paragraph.
        for (org.apache.poi.xwpf.usermodel.XWPFRun run : paragraph(state, (int) number(arguments, 0)).getRuns()) {
          run.setBold(bool(arguments, 1));
        }
        return Value.bool(true);
      case "add_table":
        // Tables are separate SDK objects so their cells can be addressed
        // without exposing Apache POI classes to the host.
        state.open();
        int rows = Math.max(1, (int) number(arguments, 0));
        int columns = Math.max(1, (int) number(arguments, 1));
        XWPFTable table = state.document.createTable(rows, columns);
        long tableHandle = NEXT.getAndIncrement();
        STATES.put(tableHandle, new TableState(table));
        return Value.object(new ObjectHandle(tableHandle));
      case "add_paragraph":
        // Return the zero-based paragraph index created by Apache POI.
        state.open();
        XWPFParagraph paragraph = state.document.createParagraph();
        paragraph.createRun().setText(string(arguments, 0));
        return Value.number(state.document.getParagraphs().size() - 1);
      case "add_heading":
        // Clamp heading levels to the DOCX Heading1–Heading6 range.
        state.open();
        int level = Math.max(1, Math.min(6, (int) number(arguments, 1)));
        XWPFParagraph heading = state.document.createParagraph();
        heading.setStyle("Heading" + level);
        heading.createRun().setText(string(arguments, 0));
        return Value.number(state.document.getParagraphs().size() - 1);
      case "replace_all":
        // Replacement operates on runs, which is how text is stored in DOCX.
        return Value.number(replace(state, string(arguments, 0), string(arguments, 1)));
      default:
        throw new IllegalArgumentException("Unknown DOCX method: " + method);
    }
  }

  @Override
  public void release(ObjectHandle object, String type) {
    // The shared ABI calls this when the host releases the object handle.
    // Close first so Apache POI resources are not left behind if the caller
    // releases an object without explicitly calling close().
    Object raw = STATES.remove(object.value());
    if (raw instanceof State) {
      State state = (State) raw;
      try {
        state.close();
      } catch (Exception ignored) {
        // Release cannot report a checked close failure through this callback.
      }
    }
  }

  /**
   * Java-side state hidden behind a generic ABI object handle.
   */
  private static final class State {
    XWPFDocument document;

    /**
     * Closes the current POI document, if one exists.
     */
    void close() throws Exception {
      if (document != null) {
        document.close();
      }
      document = null;
    }

    /**
     * Ensures an operation that needs a document is not called too early.
     */
    void open() {
      if (document == null) {
        throw new IllegalStateException("DOCX document is not open.");
      }
    }
  }

  /**
   * Opaque table state returned by docx.add_table(). The table remains owned
   * by its parent XWPFDocument; this object only provides safe indexed access
   * through the generic plugin API.
   */
  private static final class TableState {
    final XWPFTable table;

    TableState(XWPFTable table) {
      this.table = table;
    }
  }
}
