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
 */
public final class DocxSdkPlugin implements NativePlugin {
  private static final AtomicLong NEXT = new AtomicLong(1);
  private static final Map<Long, State> STATES = new ConcurrentHashMap<>();
  private static final PluginDescriptor DESCRIPTOR = PluginDescriptor.builder("libDOCX", "1.1").capabilities(PluginInfo.OBJECTS).object(new PluginDescriptor.ObjectType("docx", List.of(), List.of(), List.of(new PluginDescriptor.Method("new_file", List.of(), "boolean"), new PluginDescriptor.Method("open", List.of(new PluginDescriptor.Parameter("path", "string", false)), "boolean"), new PluginDescriptor.Method("save", List.of(new PluginDescriptor.Parameter("path", "string", false)), "boolean"), new PluginDescriptor.Method("close", List.of(), "boolean"), new PluginDescriptor.Method("is_open", List.of(), "boolean"), new PluginDescriptor.Method("add_paragraph", List.of(new PluginDescriptor.Parameter("text", "string", false)), "number"), new PluginDescriptor.Method("add_heading", List.of(new PluginDescriptor.Parameter("text", "string", false), new PluginDescriptor.Parameter("level", "number", false)), "number"), new PluginDescriptor.Method("replace_all", List.of(new PluginDescriptor.Parameter("find", "string", false), new PluginDescriptor.Parameter("replace", "string", false)), "number")))).build();

  private static String string(List<Value> values, int index) {
    return (String) values.get(index).value();
  }

  private static double number(List<Value> values, int index) {
    return ((Number) values.get(index).value()).doubleValue();
  }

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
    return new PluginInfo("libDOCX", "1.1", "", PluginInfo.OBJECTS);
  }

  @Override
  public PluginDescriptor descriptor() {
    return DESCRIPTOR;
  }

  @Override
  public Value construct(String type, List<Value> arguments) {
    if (!"docx".equals(type)) {
      throw new IllegalArgumentException("Unknown DOCX object: " + type);
    }
    long handle = NEXT.getAndIncrement();
    STATES.put(handle, new State());
    return Value.object(new ObjectHandle(handle));
  }

  @Override
  public Value method(ObjectHandle object, String type, String method, List<Value> arguments) throws Exception {
    State state = STATES.get(object.value());
    if (state == null) {
      throw new IllegalStateException("Unknown DOCX handle");
    }
    switch (method) {
      case "new_file":
        state.close();
        state.document = new XWPFDocument();
        return Value.bool(true);
      case "open":
        state.close();
        try (FileInputStream input = new FileInputStream(string(arguments, 0))) {
          state.document = new XWPFDocument(input);
        }
        return Value.bool(true);
      case "save":
        state.open();
        try (FileOutputStream output = new FileOutputStream(string(arguments, 0))) {
          state.document.write(output);
        }
        return Value.bool(true);
      case "close":
        state.close();
        return Value.bool(true);
      case "is_open":
        return Value.bool(state.document != null);
      case "add_paragraph":
        state.open();
        XWPFParagraph paragraph = state.document.createParagraph();
        paragraph.createRun().setText(string(arguments, 0));
        return Value.number(state.document.getParagraphs().size() - 1);
      case "add_heading":
        state.open();
        int level = Math.max(1, Math.min(6, (int) number(arguments, 1)));
        XWPFParagraph heading = state.document.createParagraph();
        heading.setStyle("Heading" + level);
        heading.createRun().setText(string(arguments, 0));
        return Value.number(state.document.getParagraphs().size() - 1);
      case "replace_all":
        return Value.number(replace(state, string(arguments, 0), string(arguments, 1)));
      default:
        throw new IllegalArgumentException("Unknown DOCX method: " + method);
    }
  }

  @Override
  public void release(ObjectHandle object, String type) {
    STATES.remove(object.value());
  }

  private static final class State {
    XWPFDocument document;

    void close() throws Exception {
      if (document != null) {
        document.close();
      }
      document = null;
    }

    void open() {
      if (document == null) {
        throw new IllegalStateException("DOCX document is not open.");
      }
    }
  }
}
