module dev.erst.gridgrind.engine {
  requires transitive dev.erst.gridgrind.core;
  requires java.desktop;
  requires java.xml;
  requires java.xml.crypto;
  requires static com.google.errorprone.annotations;
  requires static org.jspecify;
  requires dev.erst.gridgrind.nativeprovider;
  requires org.apache.poi.poi;
  requires org.apache.poi.ooxml;
  requires org.apache.santuario.xmlsec;

  exports dev.erst.gridgrind.engine.api;
  exports dev.erst.gridgrind.engine.runtime to
      dev.erst.gridgrind.cli;

  opens dev.erst.gridgrind.engine.security.spi to
      java.xml.crypto;
}
