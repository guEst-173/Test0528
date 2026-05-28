package com.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import javax.swing.*;
import java.awt.*;
import java.awt.event.ActionEvent;
import java.awt.event.ActionListener;
import java.io.FileOutputStream;
import java.io.IOException;
import java.sql.*;

public class DatabaseToExcelApp extends JFrame {

    // 資料庫連線資訊 (請根據您的本地設定修改)
    private static final String DB_URL = "jdbc:sqlserver://localhost:1433;databaseName=myTest0528;encrypt=false;trustServerCertificate=true";
    private static final String DB_USER = "sa";
    private static final String DB_PASSWORD = "1234";
    
    // 欲導出的資料表名稱
    private static final String TABLE_NAME = "a"; 

    public DatabaseToExcelApp() {
        // 初始化視窗設定
        setTitle("SQL Server 資料匯出工具");
        setSize(400, 200);
        setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
        setLocationRelativeTo(null); // 視窗置中
        setLayout(new GridBagLayout());

        // 建立按鈕
        JButton exportButton = new JButton("下載資料庫內容為 (.xlsx)");
        exportButton.setFont(new java.awt.Font("Microsoft JhengHei", java.awt.Font.BOLD, 14));
        
        // 監聽按鈕點擊事件
        exportButton.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                // 跳出檔案選擇器，讓使用者決定存檔路徑
                JFileChooser fileChooser = new JFileChooser();
                fileChooser.setDialogTitle("選擇儲存位置");
                fileChooser.setSelectedFile(new java.io.File("database_export.xlsx"));
                
                int userSelection = fileChooser.showSaveDialog(DatabaseToExcelApp.this);
                
                if (userSelection == JFileChooser.APPROVE_OPTION) {
                    String filePath = fileChooser.getSelectedFile().getAbsolutePath();
                    // 確保副檔名為 .xlsx
                    if (!filePath.toLowerCase().endsWith(".xlsx")) {
                        filePath += ".xlsx";
                    }
                    
                    // 執行匯出
                    exportDataToExcel(filePath);
                }
            }
        });

        add(exportButton);
    }

    // 核心功能：從 SQL Server 讀取資料並寫入 Excel
    private void exportDataToExcel(String filePath) {
        try {
            // 💡 手動載入 SQL Server 驅動
            Class.forName("com.microsoft.sqlserver.jdbc.SQLServerDriver");
            
            // 使用 Java 7+ 的 try-with-resources 自動關閉資源
            try (Connection conn = DriverManager.getConnection(DB_URL, DB_USER, DB_PASSWORD);
                 Statement stmt = conn.createStatement();
                 ResultSet rs = stmt.executeQuery("SELECT * FROM " + TABLE_NAME);
                 Workbook workbook = new XSSFWorkbook()) {

                Sheet sheet = workbook.createSheet("資料表內容");
                ResultSetMetaData metaData = rs.getMetaData();
                int columnCount = metaData.getColumnCount();

                // 1. 建立 Excel 表頭 (欄位名稱)
                Row headerRow = sheet.createRow(0);
                for (int i = 1; i <= columnCount; i++) {
                    Cell cell = headerRow.createCell(i - 1);
                    cell.setCellValue(metaData.getColumnName(i));
                    
                    // 簡單加粗表頭樣式
                    CellStyle headerStyle = workbook.createCellStyle();
                    org.apache.poi.ss.usermodel.Font font = workbook.createFont();
                    font.setBold(true);
                    headerStyle.setFont(font);
                    cell.setCellStyle(headerStyle);
                }

                // 2. 填入資料庫內容
                int rowIndex = 1;
                while (rs.next()) {
                    Row row = sheet.createRow(rowIndex++);
                    for (int i = 1; i <= columnCount; i++) {
                        Cell cell = row.createCell(i - 1);
                        Object value = rs.getObject(i);
                        
                        if (value != null) {
                            cell.setCellValue(value.toString());
                        } else {
                            cell.setCellValue("");
                        }
                    }
                }

                // 自動調整欄寬
                for (int i = 0; i < columnCount; i++) {
                    sheet.autoSizeColumn(i);
                }

                // 3. 寫入檔案
                try (FileOutputStream fileOut = new FileOutputStream(filePath)) {
                    workbook.write(fileOut);
                }

                // 提示成功
                JOptionPane.showMessageDialog(this, "下載完成！檔案已儲存至：\n" + filePath, "成功", JOptionPane.INFORMATION_MESSAGE);
            }
        // 💡 修正點：這裡原本漏掉了一個右大括號，用來結束最外層的 try
        } catch (ClassNotFoundException ex) {
            ex.printStackTrace();
            JOptionPane.showMessageDialog(this, "找不到 SQL Server 驅動套件！", "錯誤", JOptionPane.ERROR_MESSAGE);
        } catch (SQLException ex) {
            ex.printStackTrace();
            JOptionPane.showMessageDialog(this, "資料庫連線或查詢失敗：\n" + ex.getMessage(), "錯誤", JOptionPane.ERROR_MESSAGE);
        } catch (IOException ex) {
            ex.printStackTrace();
            JOptionPane.showMessageDialog(this, "檔案寫入失敗：\n" + ex.getMessage(), "錯誤", JOptionPane.ERROR_MESSAGE);
        }
    }

    public static void main(String[] args) {
        // 在事件衍生執行緒中啟動 GUI，確保執行緒安全
        SwingUtilities.invokeLater(new Runnable() {
            @Override
            public void run() {
                new DatabaseToExcelApp().setVisible(true);
            }
        });
    }
}