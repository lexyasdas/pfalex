"""
PFA AI — Modal ile Gemma 2 27B deployment.

Kullanım:
  1. Deploy:   modal deploy modal_llm.py
  2. Test:     python modal_llm.py  (local test)

Endpoint döndürür: https://YOUR_USERNAME--pfa-gemma-chat.modal.run
"""

import modal

# ── Modal App ────────────────────────────────────────────────────────────────

app = modal.App("pfa-gemma")

# GPU image: vLLM + Gemma 2 27B
vllm_image = (
    modal.Image.debian_slim(python_version="3.11")
    .pip_install(
        "vllm==0.6.6.post1",
        "transformers",
        "torch",
    )
)

MODEL_ID = "google/gemma-2-27b-it"
MAX_MODEL_LEN = 8192


@app.cls(
    gpu=modal.gpu.A100(count=1, size="40GB"),
    image=vllm_image,
    container_idle_timeout=300,  # 5dk boşta kalırsa kapanır
    timeout=120,
    secrets=[modal.Secret.from_name("huggingface-secret")],  # HF token
)
class GemmaModel:
    """vLLM ile Gemma 2 27B servisi."""

    @modal.enter()
    def load_model(self):
        from vllm import LLM, SamplingParams
        print(f"Loading {MODEL_ID}...")
        self.llm = LLM(
            model=MODEL_ID,
            max_model_len=MAX_MODEL_LEN,
            dtype="bfloat16",
            gpu_memory_utilization=0.90,
        )
        self.default_params = SamplingParams(
            temperature=0.3,
            max_tokens=2048,
            top_p=0.9,
        )
        print("Model loaded!")

    @modal.web_endpoint(method="POST", docs=True)
    def chat(self, data: dict):
        """Chat endpoint — OpenAI-uyumlu mesaj formatı.

        Request body:
        {
            "messages": [
                {"role": "system", "content": "..."},
                {"role": "user", "content": "..."}
            ],
            "temperature": 0.3,  // optional
            "max_tokens": 2048   // optional
        }
        """
        from vllm import SamplingParams

        messages = data.get("messages", [])
        if not messages:
            return {"error": "messages alanı boş"}

        # vLLM chat template kullan
        temperature = data.get("temperature", 0.3)
        max_tokens = data.get("max_tokens", 2048)

        params = SamplingParams(
            temperature=temperature,
            max_tokens=max_tokens,
            top_p=0.9,
        )

        # Mesajları Gemma chat formatına çevir
        prompt = self._format_chat(messages)

        outputs = self.llm.generate([prompt], params)
        response_text = outputs[0].outputs[0].text.strip()

        return {
            "content": response_text,
            "model": MODEL_ID,
            "usage": {
                "prompt_tokens": len(outputs[0].prompt_token_ids),
                "completion_tokens": len(outputs[0].outputs[0].token_ids),
            }
        }

    def _format_chat(self, messages: list) -> str:
        """Mesajları Gemma 2 chat template'ine çevirir."""
        parts = []
        for msg in messages:
            role = msg["role"]
            content = msg["content"]
            if role == "system":
                # Gemma system prompt'u user mesajı olarak gömer
                parts.append(f"<start_of_turn>user\n[System Instructions]\n{content}<end_of_turn>")
                parts.append(f"<start_of_turn>model\nAnlaşıldı, bu talimatlara uyacağım.<end_of_turn>")
            elif role == "user":
                parts.append(f"<start_of_turn>user\n{content}<end_of_turn>")
            elif role == "assistant":
                parts.append(f"<start_of_turn>model\n{content}<end_of_turn>")
        # Son olarak model cevap başlat
        parts.append("<start_of_turn>model\n")
        return "\n".join(parts)


# ── Health check ──────────────────────────────────────────────────────────────

@app.function(image=modal.Image.debian_slim())
@modal.web_endpoint(method="GET", docs=True)
def health():
    """Health check endpoint."""
    return {"status": "ok", "model": MODEL_ID}


# ── Local test ────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    print("Deploying to Modal...")
    print("Run: modal deploy modal_llm.py")
    print(f"Model: {MODEL_ID}")
    print(f"GPU: A100 40GB")
