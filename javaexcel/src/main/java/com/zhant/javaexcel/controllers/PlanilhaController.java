package com.zhant.javaexcel.controllers;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.math.BigDecimal;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.ss.util.WorkbookUtil;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbookFactory;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.core.io.ByteArrayResource;
import org.springframework.http.HttpHeaders;
import org.springframework.http.HttpStatus;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.bind.annotation.ResponseBody;
import org.springframework.web.bind.annotation.RestController;
import org.springframework.web.multipart.MultipartFile;

import com.zhant.javaexcel.models.User;
import com.zhant.javaexcel.repositories.UserRepository;

@RestController
@RequestMapping("/api/users")
public class PlanilhaController {

	@Autowired
	UserRepository usersRepository;
	
	@PostMapping("/")
	public List<User> upload(@RequestParam("file")MultipartFile file) throws IOException{
		
		Workbook workBook = new XSSFWorkbookFactory().create(file.getInputStream());//Pesquisar o que é Workbook
		
		Sheet planilha = workBook.getSheetAt(0);
		
		List<User> listaUsers = new ArrayList<User>();
		
		for(Row linha: planilha) {
			if(linha.getRowNum()==0) {//Ignora a primeira linha, para que não pegue os valores das variaveis
				continue;
			}
			//Cell é a representação de coluna
			
			String nome = linha.getCell(0).getStringCellValue();//Pega os valores da primeira coluna
			Integer idade = (int)linha.getCell(1).getNumericCellValue();
			LocalDate data_nascimento = linha.getCell(2).getLocalDateTimeCellValue().toLocalDate();
			BigDecimal saldo = BigDecimal.valueOf(linha.getCell(3).getNumericCellValue());
			
			User novoUsuario = new User();
			
			novoUsuario.setNome(nome);
			novoUsuario.setIdade(idade);
			novoUsuario.setData_nascimento(data_nascimento);
			novoUsuario.setSaldo(saldo);
			
			listaUsers.add(novoUsuario);
			
		}
		
		return usersRepository.saveAll(listaUsers);
		
	}
	
	@ResponseBody
	@GetMapping("/")
	public ResponseEntity<ByteArrayResource> export() throws IOException{
		List<User> listaUsuarios = usersRepository.findAll();
		
		Workbook novaPlanilha = new XSSFWorkbook();//Cria  nova planilha
		String nomeDaAba = WorkbookUtil.createSafeSheetName("[Relátorio]");//Cria de forma que os caracteres especiais sejam aceitos
		Sheet novaAba = novaPlanilha.createSheet(nomeDaAba);
		
		var headerCampos = Arrays.asList("Nome", "Idade", "Data Nascimento", "Saldo", "Gasto Mensal", "Saldo final");
		Row headerLinha = novaAba.createRow(0);//Cria o cabeçalho
		
		CellStyle headerStyle = novaPlanilha.createCellStyle();
		headerStyle.setFillForegroundColor(IndexedColors.LIGHT_BLUE.getIndex());
		headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
		
		headerStyle.setBorderBottom(BorderStyle.THIN);
		headerStyle.setBottomBorderColor(IndexedColors.BLACK.getIndex());
		
		headerStyle.setBorderLeft(BorderStyle.THIN);
		headerStyle.setLeftBorderColor(IndexedColors.BLACK.getIndex());
		
		headerStyle.setBorderRight(BorderStyle.THIN);
		headerStyle.setRightBorderColor(IndexedColors.BLACK.getIndex());
		
		headerStyle.setBorderTop(BorderStyle.THIN);
		headerStyle.setTopBorderColor(IndexedColors.BLACK.getIndex());
		
		headerCampos.forEach(campo->{
			Cell headerColuna = headerLinha.createCell(headerCampos.indexOf(campo));
			headerColuna.setCellValue(campo);
			headerColuna.setCellStyle(headerStyle);
		});//Para cada headerCampo, uma coluna
		
		listaUsuarios.forEach(usuario->{
			var usuarioAtual = usuario;
			int i = listaUsuarios.indexOf(usuario)+1;
			
			Row usuarioLinha = novaAba.createRow(i);
			
			Cell colunaNome = usuarioLinha.createCell(0);
			colunaNome.setCellValue(usuarioAtual.getNome());
			
			Cell colunaIdade = usuarioLinha.createCell(1);
			colunaIdade.setCellValue(usuarioAtual.getIdade());
			
			Cell colunaDataNascimento = usuarioLinha.createCell(2);
			colunaDataNascimento.setCellValue(usuarioAtual.getData_nascimento());
			
			Cell colunaSaldo = usuarioLinha.createCell(3);
			String ColunaSaldoLetra = CellReference.convertNumToColString(3);
			colunaSaldo.setCellValue(usuarioAtual.getSaldo().doubleValue());
			
			Cell colunaGastoMensal = usuarioLinha.createCell(4);
			String ColunaGastoMensalLetra = CellReference.convertNumToColString(4);
			colunaGastoMensal.setCellValue(250.00);
			
			Integer linhaAtual=i+1;
			
			Cell colunaSaldofinal = usuarioLinha.createCell(5);
			colunaSaldofinal.setCellFormula("("+ColunaSaldoLetra+linhaAtual+"-"+ColunaGastoMensalLetra+linhaAtual+")");	
		});
		
		HttpHeaders responseHeaders = new HttpHeaders();
		responseHeaders.setContentType(new MediaType("application", "force-download"));
		//responseHeaders.set(HttpHeaders.CONTENT_DISPOSITION, "attachment, filename=CalculoMensal.xlsx");
		responseHeaders.set(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"CalculoMensal.xlsx\"");
		
		ByteArrayOutputStream stream = new ByteArrayOutputStream();
		
		novaPlanilha.write(stream);
		novaPlanilha.close();
		
		return new ResponseEntity<ByteArrayResource>(new ByteArrayResource(stream.toByteArray()), responseHeaders, HttpStatus.OK);
		
	}
}
