import jamiebalfour.zpe.plugin.NativePlugin;
import jamiebalfour.zpe.plugin.ObjectHandle;
import jamiebalfour.zpe.plugin.PluginDescriptor;
import jamiebalfour.zpe.plugin.PluginInfo;
import jamiebalfour.zpe.plugin.Value;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;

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
  /** Generates opaque handles for DOCX objects returned to the host. */
  private static final AtomicLong NEXT = new AtomicLong(1);

  /** Keeps the Java document state behind the opaque handles. */
  private static final Map<Long, State> STATES = new ConcurrentHashMap<>();

  /**
   * Describes the public YASS-facing API. The host uses this metadata to know
   * which object can be constructed and which methods it supports.
   */
  private static final PluginDescriptor DESCRIPTOR = PluginDescriptor.builder("libDOCX", "1.1").capabilities(PluginInfo.OBJECTS).object(new PluginDescriptor.ObjectType("docx", List.of(), List.of(), List.of(new PluginDescriptor.Method("new_file", List.of(), "boolean"), new PluginDescriptor.Method("open", List.of(new PluginDescriptor.Parameter("path", "string", false)), "boolean"), new PluginDescriptor.Method("save", List.of(new PluginDescriptor.Parameter("path", "string", false)), "boolean"), new PluginDescriptor.Method("close", List.of(), "boolean"), new PluginDescriptor.Method("is_open", List.of(), "boolean"), new PluginDescriptor.Method("add_paragraph", List.of(new PluginDescriptor.Parameter("text", "string", false)), "number"), new PluginDescriptor.Method("add_heading", List.of(new PluginDescriptor.Parameter("text", "string", false), new PluginDescriptor.Parameter("level", "number", false)), "number"), new PluginDescriptor.Method("replace_all", List.of(new PluginDescriptor.Parameter("find", "string", false), new PluginDescriptor.Parameter("replace", "string", false)), "number")))).build();

  /** Reads a string argument from an SDK value. */
  private static String string(List<Value> values, int index) {
    return (String) values.get(index).value();
  }

  /** Reads a numeric argument from an SDK value. */
  private static double number(List<Value> values, int index) {
    return ((Number) values.get(index).value()).doubleValue();
  }

  /** Replaces text in every DOCX run and returns the number of matches. */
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

  @Override
  public PluginInfo info() {
    // This is general plugin metadata; the detailed object API is in descriptor().
    return new PluginInfo("libDOCX", "1.1", "", PluginInfo.OBJECTS);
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
    State state = STATES.get(object.value());
    if (state == null) {
      throw new IllegalStateException("Unknown DOCX handle");
    }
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
    State state = STATES.remove(object.value());
    if (state != null) {
      try {
        state.close();
      } catch (Exception ignored) {
        // Release cannot report a checked close failure through this callback.
      }
    }
  }

  /** Java-side state hidden behind a generic ABI object handle. */
  private static final class State {
    XWPFDocument document;

    /** Closes the current POI document, if one exists. */
    void close() throws Exception {
      if (document != null) {
        document.close();
      }
      document = null;
    }

    /** Ensures an operation that needs a document is not called too early. */
    void open() {
      if (document == null) {
        throw new IllegalStateException("DOCX document is not open.");
      }
    }
  }
}
