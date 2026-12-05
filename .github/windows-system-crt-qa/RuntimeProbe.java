import java.awt.Font;
import java.awt.image.BufferedImage;
import java.nio.file.Path;

/** Hold a real Java 27 child after loading AWT so the parent can inspect its DLL paths. */
class RuntimeProbe {
    public static void main(String[] args) throws Exception {
        System.load(Path.of(System.getProperty("java.home"), "bin", "awt.dll").toString());
        var image = new BufferedImage(16, 16, BufferedImage.TYPE_INT_ARGB);
        var graphics = image.createGraphics();
        try {
            graphics.setFont(new Font("Dialog", Font.PLAIN, 12));
            graphics.drawString("CRT", 0, 12);
        } finally {
            graphics.dispose();
        }
        System.out.println("READY");
        if (System.in.read() < 0) {
            throw new IllegalStateException("The parent did not confirm the runtime observation.");
        }
    }
}
