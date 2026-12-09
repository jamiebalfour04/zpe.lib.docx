import jamiebalfour.zpe.plugin.*;
import org.apache.poi.xwpf.usermodel.ParagraphAlignment;
import org.apache.poi.xwpf.usermodel.Document;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFFooter;
import org.apache.poi.xwpf.usermodel.XWPFHeader;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.apache.poi.xwpf.model.XWPFHeaderFooterPolicy;
import org.apache.poi.util.Units;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPageSz;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.math.BigInteger;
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
  private static final PluginDescriptor DESCRIPTOR = buildDescriptor();

  /** Builds the host-visible method catalogue for documents and tables. */
  private static PluginDescriptor buildDescriptor() {
    List<PluginDescriptor.Method> document = new ArrayList<>();
    document.add(new PluginDescriptor.Method("new_file", List.of(), "boolean"));
    document.add(new PluginDescriptor.Method("open", List.of(new PluginDescriptor.Parameter("path", "string", false)), "boolean"));
    document.add(new PluginDescriptor.Method("save", List.of(new PluginDescriptor.Parameter("path", "string", false)), "boolean"));
    document.add(new PluginDescriptor.Method("close", List.of(), "boolean"));
    document.add(new PluginDescriptor.Method("is_open", List.of(), "boolean"));
    document.add(new PluginDescriptor.Method("add_paragraph", List.of(new PluginDescriptor.Parameter("text", "string", false)), "number"));
    document.add(new PluginDescriptor.Method("remove_paragraph", List.of(new PluginDescriptor.Parameter("index", "number", false)), "boolean"));
    document.add(new PluginDescriptor.Method("add_heading", List.of(new PluginDescriptor.Parameter("text", "string", false), new PluginDescriptor.Parameter("level", "number", false)), "number"));
    document.add(new PluginDescriptor.Method("get_paragraphs", List.of(), "list"));
    document.add(new PluginDescriptor.Method("get_text", List.of(), "string"));
    document.add(new PluginDescriptor.Method("set_paragraph_alignment", List.of(new PluginDescriptor.Parameter("index", "number", false), new PluginDescriptor.Parameter("alignment", "string", false)), "boolean"));
    document.add(new PluginDescriptor.Method("set_paragraph_style", List.of(new PluginDescriptor.Parameter("index", "number", false), new PluginDescriptor.Parameter("style", "string", false)), "boolean"));
    document.add(new PluginDescriptor.Method("set_paragraph_bold", List.of(new PluginDescriptor.Parameter("index", "number", false), new PluginDescriptor.Parameter("bold", "boolean", false)), "boolean"));
    document.add(new PluginDescriptor.Method("set_paragraph_italic", List.of(new PluginDescriptor.Parameter("index", "number", false), new PluginDescriptor.Parameter("italic", "boolean", false)), "boolean"));
    document.add(new PluginDescriptor.Method("set_paragraph_font_size", List.of(new PluginDescriptor.Parameter("index", "number", false), new PluginDescriptor.Parameter("size", "number", false)), "boolean"));
    document.add(new PluginDescriptor.Method("set_paragraph_font_name", List.of(new PluginDescriptor.Parameter("index", "number", false), new PluginDescriptor.Parameter("font", "string", false)), "boolean"));
    document.add(new PluginDescriptor.Method("set_header", List.of(new PluginDescriptor.Parameter("text", "string", false)), "boolean"));
    document.add(new PluginDescriptor.Method("get_header", List.of(), "string"));
    document.add(new PluginDescriptor.Method("set_footer", List.of(new PluginDescriptor.Parameter("text", "string", false)), "boolean"));
    document.add(new PluginDescriptor.Method("get_footer", List.of(), "string"));
    document.add(new PluginDescriptor.Method("set_page_size", List.of(new PluginDescriptor.Parameter("width", "number", false), new PluginDescriptor.Parameter("height", "number", false)), "boolean"));
    document.add(new PluginDescriptor.Method("add_image", List.of(new PluginDescriptor.Parameter("path", "string", false), new PluginDescriptor.Parameter("width", "number", false), new PluginDescriptor.Parameter("height", "number", false)), "boolean"));
    document.add(new PluginDescriptor.Method("add_table", List.of(new PluginDescriptor.Parameter("rows", "number", false), new PluginDescriptor.Parameter("columns", "number", false)), "object"));
    document.add(new PluginDescriptor.Method("replace_all", List.of(new PluginDescriptor.Parameter("find", "string", false), new PluginDescriptor.Parameter("replace", "string", false)), "number"));
    List<PluginDescriptor.Method> table = List.of(
        new PluginDescriptor.Method("add_row", List.of(), "number"),
        new PluginDescriptor.Method("get_row_count", List.of(), "number"),
        new PluginDescriptor.Method("get_column_count", List.of(), "number"),
        new PluginDescriptor.Method("set_cell", List.of(new PluginDescriptor.Parameter("row", "number", false), new PluginDescriptor.Parameter("column", "number", false), new PluginDescriptor.Parameter("text", "string", false)), "boolean"),
        new PluginDescriptor.Method("get_cell", List.of(new PluginDescriptor.Parameter("row", "number", false), new PluginDescriptor.Parameter("column", "number", false)), "string"));
    return PluginDescriptor.builder("libDOCX", "1.3").capabilities(PluginInfo.OBJECTS)
        .object(new PluginDescriptor.ObjectType("docx", List.of(), List.of(), document))
        .object(new PluginDescriptor.ObjectType("docx_table", List.of(), List.of(), table)).build();
  }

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

  /** Sets the default header text, replacing the existing header paragraphs. */
  private static void setHeader(XWPFDocument document, String text) {
    XWPFHeader header = document.createHeader(org.apache.poi.wp.usermodel.HeaderFooterType.DEFAULT);
    XWPFParagraph paragraph = header.getParagraphs().isEmpty() ? header.createParagraph() : header.getParagraphs().get(0);
    paragraph.createRun().setText(text);
  }

  /** Reads the text from the first default header, if one exists. */
  private static String getHeader(XWPFDocument document) {
    if (document.getHeaderList().isEmpty()) return "";
    return document.getHeaderList().get(0).getText();
  }

  /** Sets the default footer text. */
  private static void setFooter(XWPFDocument document, String text) {
    XWPFFooter footer = document.createFooter(org.apache.poi.wp.usermodel.HeaderFooterType.DEFAULT);
    XWPFParagraph paragraph = footer.getParagraphs().isEmpty() ? footer.createParagraph() : footer.getParagraphs().get(0);
    paragraph.createRun().setText(text);
  }

  /** Reads the text from the first default footer, if one exists. */
  private static String getFooter(XWPFDocument document) {
    if (document.getFooterList().isEmpty()) return "";
    return document.getFooterList().get(0).getText();
  }

  /** Sets page width and height in inches using the DOCX section properties. */
  private static void setPageSize(XWPFDocument document, double width, double height) {
    org.openxmlformats.schemas.wordprocessingml.x2006.main.CTSectPr section = document.getDocument().getBody().isSetSectPr()
        ? document.getDocument().getBody().getSectPr() : document.getDocument().getBody().addNewSectPr();
    CTPageSz page = section.isSetPgSz() ? section.getPgSz() : section.addNewPgSz();
    page.setW(BigInteger.valueOf(Math.round(1440 * width)));
    page.setH(BigInteger.valueOf(Math.round(1440 * height)));
  }

  /** Adds a PNG, JPEG, or GIF image to a new paragraph; dimensions are inches. */
  private static void addImage(State state, String path, double width, double height) throws IOException, org.apache.poi.openxml4j.exceptions.InvalidFormatException {
    state.open();
    String lower = path.toLowerCase();
    int type = lower.endsWith(".png") ? Document.PICTURE_TYPE_PNG : lower.endsWith(".gif") ? Document.PICTURE_TYPE_GIF : Document.PICTURE_TYPE_JPEG;
    XWPFRun run = state.document.createParagraph().createRun();
    try (FileInputStream input = new FileInputStream(path)) {
      run.addPicture(input, type, path, Units.toEMU(width), Units.toEMU(height));
    }
  }

  /**
   * Dispatches operations on the table object returned by add_table().
   */
  private static Value tableMethod(TableState state, String method, List<Value> arguments) {
    if ("add_row".equals(method)) {
      XWPFTableRow row = state.table.createRow();
      return Value.number(state.table.getNumberOfRows() - 1);
    }
    if ("get_row_count".equals(method)) return Value.number(state.table.getNumberOfRows());
    if ("get_column_count".equals(method)) return Value.number(state.table.getRow(0).getTableCells().size());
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
    return new PluginInfo("libDOCX", "1.3", "", PluginInfo.OBJECTS);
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
      case "set_paragraph_style":
        // Apply a named Word paragraph style such as Normal or Title.
        paragraph(state, (int) number(arguments, 0)).setStyle(string(arguments, 1));
        return Value.bool(true);
      case "set_paragraph_bold":
        // Apply bold to every run in the selected paragraph.
        for (org.apache.poi.xwpf.usermodel.XWPFRun run : paragraph(state, (int) number(arguments, 0)).getRuns()) {
          run.setBold(bool(arguments, 1));
        }
        return Value.bool(true);
      case "set_paragraph_italic":
        // Apply italic formatting to every run in the paragraph.
        for (XWPFRun run : paragraph(state, (int) number(arguments, 0)).getRuns()) run.setItalic(bool(arguments, 1));
        return Value.bool(true);
      case "set_paragraph_font_size":
        // Font size is expressed in points, as expected by Apache POI.
        for (XWPFRun run : paragraph(state, (int) number(arguments, 0)).getRuns()) run.setFontSize((int) number(arguments, 1));
        return Value.bool(true);
      case "set_paragraph_font_name":
        // Set the font family for every run in the paragraph.
        for (XWPFRun run : paragraph(state, (int) number(arguments, 0)).getRuns()) run.setFontFamily(string(arguments, 1));
        return Value.bool(true);
      case "set_header":
        // Headers and footers are stored in separate DOCX parts.
        setHeader(state.document, string(arguments, 0));
        return Value.bool(true);
      case "get_header":
        return Value.string(getHeader(state.document));
      case "set_footer":
        setFooter(state.document, string(arguments, 0));
        return Value.bool(true);
      case "get_footer":
        return Value.string(getFooter(state.document));
      case "set_page_size":
        // Page dimensions are supplied in inches and converted to twentieths
        // of a point, the unit used by the DOCX section schema.
        setPageSize(state.document, number(arguments, 0), number(arguments, 1));
        return Value.bool(true);
      case "add_image":
        // Add a PNG, JPEG, or GIF to a new paragraph using POI's picture API.
        addImage(state, string(arguments, 0), number(arguments, 1), number(arguments, 2));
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
      case "remove_paragraph":
        // Remove the complete paragraph body element, including its runs.
        XWPFParagraph remove = paragraph(state, (int) number(arguments, 0));
        state.document.removeBodyElement(state.document.getPosOfParagraph(remove));
        return Value.bool(true);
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
