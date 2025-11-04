package exceltotb;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.sql.*;
import java.util.Vector;
import javax.swing.*;
import javax.swing.table.DefaultTableModel;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ExcelToJTable1 {

    private static JTable table;
    private static DefaultTableModel model;

    public static void main(String[] args) {
        SwingUtilities.invokeLater(() -> {
            JFrame frame = new JFrame("Excel Data Loader");
            frame.setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
            frame.setSize(900, 500);
            frame.setLayout(new BoxLayout(frame.getContentPane(), BoxLayout.Y_AXIS));

            table = new JTable();
            JScrollPane scrollPane = new JScrollPane(table);
            frame.add(scrollPane);

            JButton saveButton = new JButton("Save to Database");
            frame.add(saveButton);

            // Excel file path
            String filePath = "C:\\Users\\Dell\\Desktop\\Book1.xlsx";

            try {
                model = readExcelToTableModel(filePath);
                table.setModel(model);
                JOptionPane.showMessageDialog(frame, "Data loaded successfully!");
            } catch (Exception e) {
                e.printStackTrace();
                JOptionPane.showMessageDialog(frame, "Error: " + e.getMessage());
            }

            saveButton.addActionListener(e -> {
                try {
                    saveDataToDatabase(model);
                    JOptionPane.showMessageDialog(frame, "Data saved to database successfully!");
                } catch (Exception ex) {
                    ex.printStackTrace();
                    JOptionPane.showMessageDialog(frame, "Database Error: " + ex.getMessage());
                }
            });

            frame.setVisible(true);
        });
    }

    // Read Excel file
    public static DefaultTableModel readExcelToTableModel(String filePath) throws IOException {
        FileInputStream fis = new FileInputStream(new File(filePath));
        Workbook workbook = new XSSFWorkbook(fis);
        Sheet sheet = workbook.getSheetAt(0);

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
                    columnNames.add("Column" + (i + 1));
                }
                headerProcessed = true;
            }

            data.add(rowData);
        }

        workbook.close();
        fis.close();

        return new DefaultTableModel(data, columnNames);
    }

    // Save data to MySQL Database
   public static void saveDataToDatabase(DefaultTableModel model) throws SQLException {
    String url = "jdbc:mysql://localhost:3306/homagama_nt_motors_mar_25";
    String user = "root";       // change if needed
    String password = "dcs2019";       // change if needed

    Connection conn = DriverManager.getConnection(url, user, password);

    // Table name
    String tableName = "stock";

    // Explicit column names in your DB table
    String[] dbColumns = {
        "code", "name", "s_code", "brand", "supplier", "buy_price", 
        "market_price", "sell_price", "rack", "reorder", "expire_date", 
        "qty", "type", "name2", "id", "wholesale"
    };

    // Build INSERT query with column names
    StringBuilder query = new StringBuilder("INSERT INTO " + tableName + " (");
    for (int i = 0; i < dbColumns.length; i++) {
        query.append(dbColumns[i]);
        if (i < dbColumns.length - 1) query.append(", ");
    }
    query.append(") VALUES (");
    for (int i = 0; i < dbColumns.length; i++) {
        query.append("?");
        if (i < dbColumns.length - 1) query.append(", ");
    }
    query.append(")");

    PreparedStatement ps = conn.prepareStatement(query.toString());

    // Insert each row from JTable
    for (int i = 0; i < model.getRowCount(); i++) {
        for (int j = 0; j < dbColumns.length; j++) {
            Object value = null;
            if (j < model.getColumnCount()) {
                value = model.getValueAt(i, j);
            }
            ps.setObject(j + 1, value);
        }
        ps.addBatch();
    }

    ps.executeBatch();
    ps.close();
    conn.close();

    System.out.println("Data inserted into 'stock' table successfully!");
}

}
