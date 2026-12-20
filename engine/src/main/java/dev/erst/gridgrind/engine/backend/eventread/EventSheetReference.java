package dev.erst.gridgrind.engine.backend.eventread;

import dev.erst.gridgrind.core.vocabulary.ExcelSheetVisibility;
import org.apache.poi.openxml4j.opc.PackagePart;

/** One workbook sheet entry discovered from workbook.xml during EVENT_READ metadata parsing. */
public record EventSheetReference(String name, ExcelSheetVisibility visibility, PackagePart part) {}
