package com.example.julia.controller;

import java.io.IOException;

import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.CrossOrigin;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.bind.annotation.RestController;
import org.springframework.web.multipart.MultipartFile;

import com.example.julia.services.PdfService;

@CrossOrigin
@RequestMapping("api/pdf")
@RestController
public class PdfController {

    private final PdfService pdfService;

    // Constructor injection;
    public PdfController(PdfService pdfService) {
        this.pdfService = pdfService;
    }
    
    @PostMapping("/convert")
    public ResponseEntity<byte[]> convertPdfToWord(@RequestParam("file") MultipartFile file) throws  IOException {
        
        byte[] wordContent = pdfService.convertPdfToWord(file.getInputStream());

        return ResponseEntity.ok()
                .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"converted.docx\"")
                .contentType(MediaType.APPLICATION_OCTET_STREAM)
                .body(wordContent);
    }

}
