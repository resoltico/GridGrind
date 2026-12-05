import java.lang.foreign.FunctionDescriptor;
import java.lang.foreign.Linker;
import java.lang.foreign.ValueLayout;

public class StrictJvmProbe {
    static final class Sample {
        final String value;

        Sample(String value) {
            this.value = value;
        }
    }

    public static void main(String[] args) throws Throwable {
        if (args[0].equals("native")) {
            var linker = Linker.nativeLinker();
            var symbol = linker.defaultLookup().find("getpid").orElseThrow();
            int pid = (int) linker.downcallHandle(symbol, FunctionDescriptor.of(ValueLayout.JAVA_INT)).invokeExact();
            if (pid <= 0) {
                throw new IllegalStateException("Missing process ID");
            }
        } else {
            var sample = new Sample("before");
            var field = Sample.class.getDeclaredField("value");
            field.setAccessible(true);
            field.set(sample, "after");
            if (!field.get(sample).equals("after")) {
                throw new IllegalStateException("Missing field mutation");
            }
        }
        System.out.println("allowed");
    }
}
