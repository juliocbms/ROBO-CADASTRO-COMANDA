package org.example;

import io.github.bonigarcia.wdm.WebDriverManager;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.openqa.selenium.support.ui.ExpectedConditions;
import java.io.File;
import java.io.FileInputStream;
import java.time.Duration;
import java.util.Iterator;

public class Cartao16 {

    public static void main(String[] args) {

        WebDriverManager.chromedriver().setup();
        WebDriver driver = new ChromeDriver();
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(30));

        try {

            FileInputStream file = new FileInputStream(new File("C:\\Users\\julio.cesar\\Downloads\\robozin\\src\\main\\java\\planilha\\Restaurante.xlsx"));
            Workbook workbook = new XSSFWorkbook(file);
            Sheet sheet = workbook.getSheetAt(0); 

            Iterator<Row> rowIterator = sheet.iterator();


            if (rowIterator.hasNext()) {
                rowIterator.next();
            }
            System.out.println("Acessando o sistema...");
            driver.get("http:///#");
            driver.manage().window().maximize();


            while (rowIterator.hasNext()) {
                Row row = rowIterator.next();
                try {

                    Cell numeroCell = row.getCell(0);
                    Cell referenciaCell = row.getCell(1);


                    if (numeroCell == null || referenciaCell == null) {
                        System.err.println("Linha " + (row.getRowNum() + 1) + " está incompleta. Pulando...");
                        continue;
                    }

                    String numeroStr = "";
                    String referencia = "";


                    if (numeroCell.getCellType() == CellType.NUMERIC) {
                        numeroStr = String.valueOf((int) numeroCell.getNumericCellValue());
                    } else {
                        numeroStr = numeroCell.toString().trim();
                    }


                    if (referenciaCell.getCellType() == CellType.NUMERIC) {
                        referencia = String.valueOf((long) referenciaCell.getNumericCellValue());
                    } else {
                        referencia = referenciaCell.toString().trim();
                    }

                    System.out.printf("\nProcessando linha %d - Número: %s, Referência: %s%n",
                            row.getRowNum() + 1, numeroStr, referencia);

                    System.out.println("Acessando o formulário...");
                    wait.until(ExpectedConditions.elementToBeClickable(By.linkText("Listas"))).click();
                    wait.until(ExpectedConditions.elementToBeClickable(By.linkText("Inserir"))).click();


                    preencherCampo(wait, "Mensagem ao usuário", numeroStr);
                    preencherCampo(wait, "Mátricula", numeroStr);
                    preencherCampo(wait, "Referência 1", referencia);


                    selecionarOpcaoSelect(driver, "Tipo de usuário", "Visitante");


                    selecionarOpcaoSelect(driver, "Nível de controle", "Sempre liberado");

                    System.out.println("Todos os campos foram preenchidos com sucesso!");


                     System.out.println("Submetendo o formulário...");
                     WebElement botaoSalvar = wait.until(ExpectedConditions.elementToBeClickable(
                             By.xpath("//input[@type='submit' and contains(@value, 'Salvar')] | " +
                                     "//button[contains(text(), 'Salvar')] | " +
                                     "//a[contains(text(), 'Salvar')]")));
                     botaoSalvar.click();
                    wait.until(ExpectedConditions.elementToBeClickable(By.linkText("Voltar"))).click();

                } catch (Exception e) {
                    System.err.printf("Erro ao processar linha %d: %s%n",
                            row.getRowNum() + 1, e.getMessage());
                    e.printStackTrace();


                    try {
                        driver.get("http:///#");
                    } catch (Exception ex) {
                        System.err.println("Erro ao recuperar sistema: " + ex.getMessage());
                    }
                }
            }

            workbook.close();
            file.close();
            System.out.println("Processo concluído para todos os itens!");

        } catch (Exception e) {
            System.err.println("Erro durante a execução:");
            e.printStackTrace();
        } finally {
            System.out.println("Finalizando o navegador...");
        }
    }

    private static void preencherCampo(WebDriverWait wait, String label, String value) {
        WebElement campo = wait.until(ExpectedConditions.presenceOfElementLocated(
                By.xpath(String.format("//td[contains(text(), '%s')]/following-sibling::td/input | " +
                        "//input[contains(@name, '%s')]", label, label))));
        campo.clear();
        campo.sendKeys(value);
    }

    private static void selecionarOpcaoSelect(WebDriver driver, String label, String opcao) {
        WebElement selectElement = driver.findElement(By.xpath(
                String.format("//td[contains(text(), '%s')]/following-sibling::td/select | " +
                        "//select[contains(@name, '%s')]", label, label)));
        Select select = new Select(selectElement);
        select.selectByVisibleText(opcao);
    }
}