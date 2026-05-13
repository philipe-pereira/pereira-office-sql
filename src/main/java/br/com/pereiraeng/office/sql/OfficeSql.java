package br.com.pereiraeng.office.sql;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;

import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import br.com.pereiraeng.core.StringUtils;
import br.com.pereiraeng.office.Office;
import br.com.pereiraeng.sql.SQLadapter;

public class OfficeSql {

	/**
	 * Função que exporta para o Excel os resultados de uma busca SQL
	 * 
	 * @param file arquivo de destino
	 * @param rs   resultado da busca
	 */
	public static void export(File file, ResultSet rs) {
		XSSFWorkbook wb = Office.getWB(file);

		XSSFSheet sh = wb.createSheet();

		try {
			int col = rs.getMetaData().getColumnCount();

			// cabeçalho das colunas
			XSSFRow row = sh.createRow(0);
			for (int i = 0; i < col; i++)
				row.createCell(i).setCellValue(rs.getMetaData().getColumnName(i + 1));

			// conteúdo
			int r = 1;
			while (rs.next()) {
				row = sh.createRow(r);
				for (int i = 0; i < col; i++)
					Office.setCell(row.createCell(i), rs.getObject(i + 1));
				r++;
			}
		} catch (SQLException e) {
			e.printStackTrace();
		}

		try {
			FileOutputStream out = new FileOutputStream(file);
			wb.write(out);
			out.close();
		} catch (IOException e) {
			e.printStackTrace();
		}
	}

	/**
	 * Função que carrega o conteúdo da planilha Excel numa base de dados SQL. O
	 * nome da tabela SQL será o nome do arquivo
	 * 
	 * @param file arquivo da planilha Excel
	 * @param sql  objeto conector da base de dados
	 */
	public static void transferSQL(File file, SQLadapter sql) {
		XSSFWorkbook wb = Office.getWB(file);

		XSSFSheet sheet = wb.getSheetAt(0);

		// header
		XSSFRow row = sheet.getRow(0);
		int cn = row.getLastCellNum();
		String[] cols = new String[cn];
		for (int i = 0; i < cols.length; i++)
			cols[i] = row.getCell(i).getStringCellValue().replaceAll("\\s+", "_");

		// tipos
		row = sheet.getRow(1);
		CellType[] types = new CellType[cn];
		for (int i = 0; i < cols.length; i++)
			types[i] = row.getCell(i).getCellType();

		// criar tabela
		String table = file.getName().replaceAll("\\s+", "_");
		StringBuilder s = new StringBuilder(String.format("CREATE TABLE IF NOT EXISTS `%s` (", table));
		for (int i = 0; i < cols.length; i++)
			s.append(String.format("`%s` %s, ", cols[i], types[i] == CellType.NUMERIC ? "float" : "text"));
		s.setLength(s.length() - 2);
		s.append(") ENGINE=InnoDB DEFAULT CHARSET=utf8;");
		sql.update(s.toString());

		// cells
		int rn = sheet.getLastRowNum();
		s = new StringBuilder(
				String.format("INSERT INTO `%s`(`%s`) VALUES ", table, StringUtils.addSeparator(cols, "`, `")));
		for (int r = 1; r <= rn; r++) {
			row = sheet.getRow(r);
			if (row != null) {
				StringBuilder ss = new StringBuilder();
				boolean nnr = false;
				for (int i = 0; i < cols.length; i++) {
					XSSFCell cell = row.getCell(i);
					if (cell != null) {
						CellType type = cell.getCellType();
						boolean be = type != CellType.BLANK && type != CellType.ERROR;
						nnr |= be;
						if (be) {
							if (types[i] == CellType.NUMERIC)
								ss.append(cell.getNumericCellValue());
							else {
								ss.append("'");
								ss.append(cell.getStringCellValue());
								ss.append("'");
							}
						} else
							ss.append("NULL");
					} else
						ss.append("NULL");
					ss.append(",");
				}
				if (nnr) { // se a linha é não-nula
					s.append("(");
					s.append(ss.substring(0, ss.length() - 1));
					s.append("), ");
				}
			}
		}
		sql.update(s.substring(0, s.length() - 2));

		try {
			wb.close();
		} catch (IOException e) {
			e.printStackTrace();
		}
	}

	/**
	 * Função que exporta para o Excel o conteúdo de toda uma tabela da base de
	 * dados
	 * 
	 * @param folder diretório onde será criado a planilha do Excel
	 * @param table  nome da tabela do banco de dados a ser exportada
	 */
	public void sql2xlsx(SQLadapter sql, String folder, String table) {
		ResultSet rs = null;

		XSSFWorkbook wb = new XSSFWorkbook();

		XSSFSheet sh = wb.createSheet("DB");
		XSSFRow row = sh.createRow(0);

		try {
			String query = "SELECT * FROM " + table;

			rs = sql.query(query);

			// cabeçalho
			ResultSetMetaData rsmd = rs.getMetaData();
			int columns = rsmd.getColumnCount();
			for (int j = 1; j <= columns; j++) {
				XSSFCell cell = row.createCell(j - 1);
				cell.setCellValue(rsmd.getColumnName(j));
			}

			// para cada entrada da BD
			int y = 0;

			while (rs.next()) {
				y++;
				row = sh.createRow(y);

				for (int j = 1; j <= columns; j++) {
					XSSFCell cell = row.createCell(j - 1);
					cell.setCellValue(rs.getString(j));
				}
			}

			rs.getStatement().close();
			rs.close();

			// gerar arquivo do Excel

			File f = new File(folder + "/" + table + ".xlsx");
			FileOutputStream out = new FileOutputStream(f);
			wb.write(out);
			out.close();
		} catch (SQLException | IOException e) {
			e.printStackTrace();
		}
	}

}
