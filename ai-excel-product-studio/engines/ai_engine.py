    def _generate_with_retry(self, prompt: str, system_instruction: str = None, response_schema: dict = None, temperature: float = 0.3, max_tokens: int = 8192) -> AIResponse:
        if not self.is_available():
            return AIResponse(success=False, error="AI engine not available")
        last_error = None
        for attempt in range(self.config.gemini_max_retries):
            try:
                config_kwargs = {"temperature": temperature, "max_output_tokens": max_tokens}
                if response_schema:
                    config_kwargs["response_mime_type"] = "application/json"
                    config_kwargs["response_schema"] = response_schema
                if system_instruction:
                    config_kwargs["system_instruction"] = system_instruction
                
                # Build config dynamically based on available types
                if HAS_GENAI and types:
                    generate_config = types.GenerateContentConfig(**config_kwargs)
                else:
                    # Fallback: pass as dict
                    generate_config = config_kwargs
                
                response = self.client.models.generate_content(model=self.config.gemini_model, contents=prompt, config=generate_config)
                return AIResponse(success=True, data=response.parsed or {"text": response.text}, raw_response=response.text, model_used=self.config.gemini_model, tokens_used=getattr(response.usage_metadata, 'total_token_count', None) if response.usage_metadata else None)
            except Exception as e:
                last_error = e
                logger.warning(f"Attempt {attempt + 1} failed: {e}")
                if attempt < self.config.gemini_max_retries - 1:
                    time.sleep(2 ** attempt)
        return AIResponse(success=False, error=f"Failed after {self.config.gemini_max_retries} attempts: {last_error}")
