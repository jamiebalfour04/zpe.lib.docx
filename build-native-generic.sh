#!/usr/bin/env bash
set -euo pipefail

GRAAL_HOME="${GRAAL_HOME:-${GRAALVM_HOME:-$HOME/.sdkman/candidates/java/current}}"
JAVAC_BIN="$GRAAL_HOME/bin/javac"
NATIVE_IMAGE_BIN="$GRAAL_HOME/bin/native-image"
if [[ "${RUNNER_OS:-}" == "Windows" ]]; then
  if [[ "$GRAAL_HOME" == *:* ]]; then GRAAL_HOME="$(cygpath -u "$GRAAL_HOME")"; fi
  JAVAC_BIN="$GRAAL_HOME/bin/javac.exe"
  NATIVE_IMAGE_BIN="$GRAAL_HOME/bin/native-image.cmd"
fi
RUNTIME_JAR="${ZPE_RUNTIME_JAR:-}"
BUILDER_CP="${ZPE_BUILDER_CP:-$RUNTIME_JAR}"
DEPENDENCY_DIR="${ZPE_DEPENDENCY_DIR:-build/native-dependencies}"
BUILD_DIR="${BUILD_DIR:-build/native-generic}"
PROJECT_ROOT="$(pwd)"
if [[ -z "$RUNTIME_JAR" || ! -f "$RUNTIME_JAR" ]]; then
  printf 'Set ZPE_RUNTIME_JAR to the ZPE runtime JAR containing the generic plugin SDK.\n' >&2
  exit 1
fi
if [[ ! -f "$JAVAC_BIN" || ! -f "$NATIVE_IMAGE_BIN" ]]; then
  printf 'GraalVM Native Image was not found under %s.\n' "$GRAAL_HOME" >&2
  exit 1
fi
mkdir -p "$BUILD_DIR/classes/META-INF" "$BUILD_DIR/fat"
SEP=":"; [[ "${RUNNER_OS:-}" == "Windows" ]] && SEP=";"
CP="$RUNTIME_JAR"
for dependency in "$DEPENDENCY_DIR"/*.jar; do CP="$CP:$dependency"; done
if [[ "$SEP" == ";" ]]; then CP="$RUNTIME_JAR"; for dependency in "$DEPENDENCY_DIR"/*.jar; do CP="$CP;$dependency"; done; fi
"$JAVAC_BIN" --release 11 -cp "$CP" -d "$BUILD_DIR/classes" src/DocxSdkPlugin.java
cp META-INF/zpe-native-plugin.properties "$BUILD_DIR/classes/META-INF/zpe-native-plugin.properties"
for dependency in "$DEPENDENCY_DIR"/*.jar; do
  (cd "$BUILD_DIR/fat" && jar xf "$PROJECT_ROOT/$dependency")
done
cp -R "$BUILD_DIR/classes/." "$BUILD_DIR/fat/"
jar cf "$BUILD_DIR/zpe.lib.docx.jar" -C "$BUILD_DIR/fat" .
java -cp "$BUILDER_CP" jamiebalfour.zpe.core.plugins.ZPEPluginNativeBuilder "$BUILD_DIR/zpe.lib.docx.jar" "$GRAAL_HOME"
