package exceltotb;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.util.Vector;
import javax.swing.*;
import javax.swing.table.DefaultTableModel;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ExcelToJTable {

    public static void main(String[] args) {
        SwingUtilities.invokeLater(() -> {
            JFrame frame = new JFrame("Excel Data Loader");
            frame.setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
            frame.setSize(800, 500);

            JTable table = new JTable();
            JScrollPane scrollPane = new JScrollPane(table);
            frame.add(scrollPane);

            // Excel file path
            String filePath = "C:\\Users\\Dell\\Desktop\\abcs.xlsx";

            try {
                DefaultTableModel model = readExcelToTableModel(filePath);
                table.setModel(model);
                JOptionPane.showMessageDialog(frame, "Data loaded successfully!");
            } catch (Exception e) {
                e.printStackTrace();
                JOptionPane.showMessageDialog(frame, "Error: " + e.getMessage());
            }

            frame.setVisible(true);
        });
    }

    public static DefaultTableModel readExcelToTableModel(String filePath) throws IOException {
        FileInputStream fis = new FileInputStream(new File(filePath));
        Workbook workbook = new XSSFWorkbook(fis);
        Sheet sheet = workbook.getSheetAt(0); // First sheet

        Vector<String> columnNames = new Vector<>();
        Vector<Vector<Object>> data = new Vector<>();

        boolean headerProcessed = false;

        for (Row row : sheet) {
            Vector<Object> rowData = new Vector<>();

            for (Cell cell : row) {
                switch (cell.getCellType()) {
                    case STRING:
                        rowData.add(cell.getStringCellValue());
                        break;
                    case NUMERIC:
                        if (DateUtil.isCellDateFormatted(cell))
                            rowData.add(cell.getDateCellValue());
                        else
                            rowData.add(cell.getNumericCellValue());
                        break;
                    case BOOLEAN:
                        rowData.add(cell.getBooleanCellValue());
                        break;
                    case FORMULA:
                        rowData.add(cell.getCellFormula());
                        break;
                    default:
                        rowData.add("");
                }
            }

            if (!headerProcessed) {
                for (int i = 0; i < rowData.size(); i++) {
                    columnNames.add("Column " + (i + 1));
                }
                headerProcessed = true;
            }

            data.add(rowData);
        }

        workbook.close();
        fis.close();

        return new DefaultTableModel(data, columnNames);
    }
}
