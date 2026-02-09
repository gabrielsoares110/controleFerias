package org.ferias;


import org.apache.poi.ss.usermodel.*;
import org.ferias.modelo.TabelaPessoa;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.time.LocalDate;
import java.time.ZoneId;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.List;
import java.util.Scanner;

public class Main {
    static List<TabelaPessoa> pessoas = new ArrayList<>();

    static void main() throws IOException {

        int menu = 0;
        Scanner leitor = new Scanner(System.in);

        while (menu != 10){
            System.out.println(
                    """
                    *******************Verificacao de Ferias*****************
                    *    1: Leitura dos dados
                    *    2: Verificacao Simples
                    *    10: Sair         
                            """
            );
            menu = leitor.nextInt();
            if(menu == 1){
                lerArquivo();
                System.out.println(pessoas);
            }
        }
    }

    public static void lerArquivo() throws IOException {
        Scanner leitor = new Scanner(System.in);
        String caminhoArquivo ="";
        System.out.println("""
                *******************Leitura dos dados*****************
                * Insira o nome da planilha:
                
                """);
        caminhoArquivo = leitor.nextLine();
        FileInputStream fis = new FileInputStream(new File("/home/gabrielss/Documentos/Projects/Java/controleFeriasCap/"+caminhoArquivo+".xlsx"));
        Workbook workbook = WorkbookFactory.create(fis);

        Sheet sheet = workbook.getSheetAt(0);
        int lastRow = sheet.getLastRowNum();

        for (int i = 2; i <= lastRow; i++) {
            Row row = sheet.getRow(i);
            if (row == null) continue;
            String nome = getCellAsString(row.getCell(0));
            Integer idade = getCellAsInteger(row.getCell(1));
            LocalDate data = getCellAsLocalDate(row.getCell(2));
            String projeto = getCellAsString(row.getCell(3));

            TabelaPessoa pessoa = new TabelaPessoa(nome, idade, data, projeto);
            pessoas.add(pessoa);
            if (nome == null || nome.isBlank()) continue;
        }

        workbook.close();
        String filtroProjeto = "";
        System.out.println("* Leitura realizada com Sucesso");
        System.out.println("* Digite qual projeto devera ser filtrado:");
        filtroProjeto = leitor.nextLine();
        pessoas = filtraListaPessoas(filtroProjeto);
    }

    private static List<TabelaPessoa> filtraListaPessoas(String filtro){
        return pessoas.stream()
                .filter(p -> p.getProjeto() != null)
                .filter(p -> p.getProjeto().equalsIgnoreCase(filtro))
                .toList();
    }

    private static String getCellAsString(Cell cell) {
        if (cell == null) return null;

        return switch (cell.getCellType()) {
            case STRING -> cell.getStringCellValue().trim();
            case NUMERIC -> String.valueOf((long) cell.getNumericCellValue());
            case BOOLEAN -> String.valueOf(cell.getBooleanCellValue());
            default -> null;
        };
    }

    private static Integer getCellAsInteger(Cell cell) {
        if (cell == null) return null;

        return switch (cell.getCellType()) {
            case NUMERIC -> (int) cell.getNumericCellValue();
            case STRING -> Integer.parseInt(cell.getStringCellValue().trim());
            default -> null;
        };
    }

    private static LocalDate getCellAsLocalDate(Cell cell) {
        if (cell == null) return null;

        if (cell.getCellType() == CellType.NUMERIC && DateUtil.isCellDateFormatted(cell)) {
            return cell.getDateCellValue()
                    .toInstant()
                    .atZone(ZoneId.systemDefault())
                    .toLocalDate();
        }

        if (cell.getCellType() == CellType.STRING) {
            String value = cell.getStringCellValue().trim();

            try {
                return LocalDate.parse(value); // ISO: yyyy-MM-dd
            } catch (Exception ignored) {}

            try {
                return LocalDate.parse(value, DateTimeFormatter.ofPattern("dd/MM/yyyy"));
            } catch (Exception ignored) {}
        }

        return null;
    }
}
