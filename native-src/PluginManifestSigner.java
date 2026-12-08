import java.nio.charset.StandardCharsets;
import java.nio.file.*;
import java.security.*;
import java.security.spec.*;
import java.util.Base64;

/** Creates the signed manifest consumed by ZPE's native plugin loader. */
public final class PluginManifestSigner {
  public static void main(String[] args) throws Exception {
    if (args.length != 4) throw new IllegalArgumentException("usage: PluginManifestSigner <key> <plugin> <version> <output>");
    String[] key = Files.readString(Path.of(args[0])).trim().split("\\R");
    KeyFactory factory = KeyFactory.getInstance("Ed25519");
    PrivateKey privateKey = factory.generatePrivate(new PKCS8EncodedKeySpec(Base64.getDecoder().decode(key[0])));
    String unsigned = "{\"format\":1,\"builder\":\"ZPE\",\"plugin\":\"" + args[1]
        + "\",\"version\":\"" + args[2] + "\",\"capabilities\":[\"filesystem\"]}";
    Signature signer = Signature.getInstance("Ed25519");
    signer.initSign(privateKey);
    signer.update(unsigned.getBytes(StandardCharsets.UTF_8));
    String manifest = unsigned.substring(0, unsigned.length() - 1)
        + ",\"publicKey\":\"" + key[1] + "\",\"signature\":\""
        + Base64.getEncoder().encodeToString(signer.sign()) + "}";
    Files.writeString(Path.of(args[3]), manifest, StandardCharsets.UTF_8);
  }
}
