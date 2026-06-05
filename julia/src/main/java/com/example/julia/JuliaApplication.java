package com.example.julia;

import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;
import org.springframework.ai.model.google.genai.autoconfigure.chat.GoogleGenAiChatAutoConfiguration;

@SpringBootApplication(exclude = {
    GoogleGenAiChatAutoConfiguration.class
})
public class JuliaApplication {

	public static void main(String[] args) {
		SpringApplication.run(JuliaApplication.class, args);
	}

}
