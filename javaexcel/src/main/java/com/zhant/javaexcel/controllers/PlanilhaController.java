package com.zhant.javaexcel.controllers;

import java.io.IOException;
import java.math.BigDecimal;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.List;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbookFactory;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RequestParam;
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
}
