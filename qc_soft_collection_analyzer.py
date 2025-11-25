# 📊 PROFESSIONAL QC ANALYZER FOR SOFT COLLECTION
# Анализ по регламенту Quality Control of Soft Collection Unit

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import os
from datetime import datetime

def analyze_call_by_qc_standards(text):
    """
    Анализ звонка по стандартам QC Soft Collection Unit
    """
    total_score = 0
    max_score = 100
    feedback = []
    details = {}
    
    text_lower = text.lower()
    
    # 1. ПРИВЕТСТВИЕ И ПРОЩАНИЕ, ИДЕНТИФИКАЦИЯ (5%)
    greeting_score = 0
    greeting_feedback = []
    
    # Проверяем компоненты приветствия
    greeting_words = ["здравствуйте", "добрый день", "добрый вечер", "ассалому алайкум"]
    goodbye_words = ["до свидания", "всего доброго", "хорошего дня", "всего хорошего"]
    identification_words = ["меня зовут", "это variant", "variant retail finance"]
    
    has_greeting = any(word in text_lower for word in greeting_words)
    has_goodbye = any(word in text_lower for word in goodbye_words) 
    has_identification = any(word in text_lower for word in identification_words)
    
    components_count = sum([has_greeting, has_goodbye, has_identification])
    
    if components_count == 3:
        greeting_score = 5
        greeting_feedback.append("✅ Все компоненты: приветствие, прощание, идентификация")
    elif components_count == 2:
        greeting_score = 2.5
        greeting_feedback.append("⚠️ Присутствуют 2 из 3 компонентов")
    elif components_count == 1:
        greeting_score = 0.5
        greeting_feedback.append("❌ Присутствует только 1 компонент")
    else:
        greeting_score = 0
        greeting_feedback.append("❌ Отсутствуют все компоненты")
    
    total_score += greeting_score
    feedback.extend(greeting_feedback)
    details["приветствие_прощание"] = f"{greeting_score}/5"
    
    # 2. ЭТИКА ОБЩЕНИЯ (5%)
    ethics_score = 5
    ethics_feedback = []
    
    # Проверяем нарушения этики
    violations = []
    
    # Упущение инициативы (упрощенная проверка)
    if "не знаю" in text_lower or "не уверен" in text_lower:
        violations.append("упущение инициативы")
        ethics_score -= 0.5
    
    # Провокационное поведение
    provocative_words = ["дурак", "идиот", "тупой", "дебил", "придурок"]
    if any(word in text_lower for word in provocative_words):
        violations.append("провокационное поведение")
        ethics_score -= 0.5
    
    # Затягивание разговора (косвенная проверка по длине текста)
    if len(text) > 800:  # Примерный порог для длинного разговора
        violations.append("возможное затягивание")
        ethics_score -= 0.5
    
    if violations:
        ethics_feedback.append(f"⚠️ Нарушения этики: {', '.join(violations)}")
    else:
        ethics_feedback.append("✅ Этика общения: соблюдена")
    
    total_score += ethics_score
    feedback.extend(ethics_feedback)
    details["этика_общения"] = f"{ethics_score}/5"
    
    # 3. ЛЕГЕНДИРОВАНИЕ (15%)
    legend_score = 0
    legend_feedback = []
    
    # Должностное легендирование (компетенция)
    competence_words = ["руководитель", "менеджер", "специалист", "отдел", "контроль"]
    # Техническое легендирование (эскалация)  
    escalation_words = ["передать", "эскалация", "следующий уровень", "руководство", "контроль"]
    
    has_competence = any(word in text_lower for word in competence_words)
    has_escalation = any(word in text_lower for word in escalation_words)
    
    if has_competence and has_escalation:
        legend_score = 15
        legend_feedback.append("✅ Полное легендирование: компетенция + эскалация")
    elif has_competence:
        legend_score = 7.5
        legend_feedback.append("⚠️ Только должностное легендирование")
    elif has_escalation:
        legend_score = 7.5  
        legend_feedback.append("⚠️ Только техническое легендирование")
    else:
        legend_score = 0
        legend_feedback.append("❌ Отсутствует легендирование")
    
    total_score += legend_score
    feedback.extend(legend_feedback)
    details["легендирование"] = f"{legend_score}/15"
    
    # 4. ИНФОРМАЦИЯ О ЗАДОЛЖЕННОСТИ (10%)
    debt_score = 0
    debt_feedback = []
    
    # Сумма задолженности
    amount_indicators = ["сумм", "задолженност", "долг", "оплат", "тенге", "сум"]
    # Срок просрочки
    period_indicators = ["дн", "просрочк", "срок", "длительностью", "период"]
    
    has_amount = any(word in text_lower for word in amount_indicators)
    has_period = any(word in text_lower for word in period_indicators)
    
    if has_amount and has_period:
        debt_score = 10
        debt_feedback.append("✅ Полная информация: сумма + срок просрочки")
    elif has_amount or has_period:
        debt_score = 5
        debt_feedback.append("⚠️ Частичная информация о задолженности")
    else:
        debt_score = 0
        debt_feedback.append("❌ Отсутствует информация о задолженности")
    
    total_score += debt_score
    feedback.extend(debt_feedback)
    details["информация_задолженность"] = f"{debt_score}/10"
    
    # 5. АРГУМЕНТАЦИЯ (20%)
    argument_score = 0
    argument_feedback = []
    
    # Нормативная аргументация
    normative_words = ["договор", "пункт", "соглашение", "обязательств", "условия", "норма"]
    # Стандартная аргументация
    standard_words = ["нужно", "должен", "требуется", "обязан", "следует"]
    
    has_normative = any(word in text_lower for word in normative_words)
    has_standard = any(word in text_lower for word in standard_words)
    
    if has_normative:
        argument_score = 20
        argument_feedback.append("✅ Нормативная аргументация")
    elif has_standard:
        argument_score = 10
        argument_feedback.append("⚠️ Стандартная аргументация")
    else:
        argument_score = 0
        argument_feedback.append("❌ Отсутствует аргументация")
    
    total_score += argument_score
    feedback.extend(argument_feedback)
    details["аргументация"] = f"{argument_score}/20"
    
    # 6. МАНИПУЛЯЦИЯ (10%)
    manipulation_score = 0
    manipulation_feedback = []
    
    # Развернутая манипуляция
    detailed_manipulation = ["выбор", "путь", "вариант", "рекомендую", "советую"]
    # Формальная манипуляция
    formal_manipulation = ["лучше", "выгоднее", "удобнее"]
    
    has_detailed = any(word in text_lower for word in detailed_manipulation)
    has_formal = any(word in text_lower for word in formal_manipulation)
    
    if has_detailed:
        manipulation_score = 10
        manipulation_feedback.append("✅ Развернутая манипуляция")
    elif has_formal:
        manipulation_score = 5
        manipulation_feedback.append("⚠️ Формальная манипуляция")
    else:
        manipulation_score = 0
        manipulation_feedback.append("❌ Отсутствует манипуляция")
    
    total_score += manipulation_score
    feedback.extend(manipulation_feedback)
    details["манипуляция"] = f"{manipulation_score}/10"
    
    # 7. ТРЕБОВАНИЯ И СПОСОБ ОПЛАТЫ (15%)
    requirements_score = 0
    requirements_feedback = []
    
    # Конкретный срок
    deadline_words = ["до", "число", "дата", "срок", "когда"]
    # Способы оплаты
    payment_words = ["оплат", "перевод", "карт", "банк", "касс", "терминал"]
    # Требование
    requirement_words = ["требую", "обязан", "должен", "необходимо"]
    
    components = [
        any(word in text_lower for word in deadline_words),
        any(word in text_lower for word in payment_words), 
        any(word in text_lower for word in requirement_words)
    ]
    
    components_count = sum(components)
    
    if components_count == 3:
        requirements_score = 15
        requirements_feedback.append("✅ Полные требования: срок + способ оплаты + требование")
    elif components_count == 2:
        requirements_score = 10
        requirements_feedback.append("⚠️ Частичные требования (2 компонента)")
    elif components_count == 1:
        requirements_score = 5
        requirements_feedback.append("❌ Минимальные требования (1 компонент)")
    else:
        requirements_score = 0
        requirements_feedback.append("❌ Отсутствуют требования")
    
    total_score += requirements_score
    feedback.extend(requirements_feedback)
    details["требования_оплата"] = f"{requirements_score}/15"
    
    # 8. ПОДВЕДЕНИЕ ИТОГОВ (10%)
    summary_score = 0
    summary_feedback = []
    
    # Фиксация разговора
    fixation_words = ["фиксирую", "записываю", "отмечаю", "заношу", "протокол"]
    
    has_fixation = any(word in text_lower for word in fixation_words)
    
    if has_fixation:
        summary_score = 10
        summary_feedback.append("✅ Подведение итогов с фиксацией")
    else:
        summary_score = 5
        summary_feedback.append("⚠️ Подведение итогов без фиксации")
    
    total_score += summary_score
    feedback.extend(summary_feedback)
    details["подведение_итогов"] = f"{summary_score}/10"
    
    # Определяем качество по итоговому баллу
    if total_score >= 80:
        quality = "ОТЛИЧНО"
        quality_color = "00FF00"
    elif total_score >= 60:
        quality = "ХОРОШО" 
        quality_color = "FFFF00"
    elif total_score >= 40:
        quality = "УДОВЛЕТВОРИТЕЛЬНО"
        quality_color = "FFA500"
    else:
        quality = "НЕУДОВЛЕТВОРИТЕЛЬНО"
        quality_color = "FF0000"
    
    return total_score, max_score, feedback, details, quality, quality_color

def create_qc_excel_report(results, filename="qc_call_analysis_report.xlsx"):
    """
    Создает профессиональный Excel отчет по стандартам QC
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "QC Анализ звонков"
    
    # Заголовки по стандартам QC
    headers = ["ID", "Оператор", "Общий балл", "Качество", 
               "Приветствие (5%)", "Этика (5%)", "Легендирование (15%)",
               "Задолженность (10%)", "Аргументация (20%)", "Манипуляция (10%)",
               "Требования (15%)", "Итоги (10%)"]
    
    # Стили для заголовков
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    
    # Записываем заголовки
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    
    # Записываем данные
    for row, result in enumerate(results, 2):
        ws.cell(row=row, column=1, value=row-1)
        ws.cell(row=row, column=2, value=result['operator'])
        ws.cell(row=row, column=3, value=result['score'])
        ws.cell(row=row, column=4, value=result['quality'])
        
        # Детальные баллы по критериям
        ws.cell(row=row, column=5, value=result['details']['приветствие_прощание'])
        ws.cell(row=row, column=6, value=result['details']['этика_общения'])
        ws.cell(row=row, column=7, value=result['details']['легендирование'])
        ws.cell(row=row, column=8, value=result['details']['информация_задолженность'])
        ws.cell(row=row, column=9, value=result['details']['аргументация'])
        ws.cell(row=row, column=10, value=result['details']['манипуляция'])
        ws.cell(row=row, column=11, value=result['details']['требования_оплата'])
        ws.cell(row=row, column=12, value=result['details']['подведение_итогов'])
        
        # Закрашиваем ячейку качества
        quality_cell = ws.cell(row=row, column=4)
        quality_fill = PatternFill(start_color=result['quality_color'], end_color=result['quality_color'], fill_type="solid")
        quality_cell.fill = quality_fill
    
    # Настраиваем ширину колонок
    column_widths = [8, 20, 12, 15, 15, 10, 15, 15, 15, 15, 15, 12]
    for col, width in enumerate(column_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width
    
    wb.save(filename)
    print(f"📊 QC Excel отчет сохранен: {filename}")

def main():
    print("=" * 70)
    print("📊 PROFESSIONAL QC ANALYZER - SOFT COLLECTION UNIT")
    print("Анализ по регламенту Quality Control")
    print("=" * 70)
    
    # Анализируем звонки из папки calls
    calls_path = "calls"
    
    if not os.path.exists(calls_path):
        print("❌ Папка calls не найдена!")
        return
    
    files = [f for f in os.listdir(calls_path) if f.endswith('.txt')]
    
    if not files:
        print("❌ В папке calls нет .txt файлов!")
        return
    
    print(f"🔍 Найдено файлов для анализа: {len(files)}")
    
    results = []
    
    for filename in files:
        try:
            file_path = os.path.join(calls_path, filename)
            with open(file_path, 'r', encoding='utf-8') as file:
                text = file.read()
            
            operator_name = filename.replace('.txt', '').replace('_', ' ').title()
            
            print(f"\n📞 Анализирую: {filename}")
            print(f"   Оператор: {operator_name}")
            
            # Анализируем по стандартам QC
            score, max_score, feedback, details, quality, quality_color = analyze_call_by_qc_standards(text)
            
            results.append({
                'operator': operator_name,
                'text': text.strip(),
                'score': score,
                'max_score': max_score,
                'feedback': feedback,
                'details': details,
                'quality': quality,
                'quality_color': quality_color
            })
            
            print(f"   Оценка: {score}/{max_score} - {quality}")
            
            # Показываем ключевые критерии
            print(f"   Ключевые показатели:")
            print(f"     - Легендирование: {details['легендирование']}")
            print(f"     - Аргументация: {details['аргументация']}")
            print(f"     - Требования: {details['требования_оплата']}")
            
        except Exception as e:
            print(f"❌ Ошибка при анализе {filename}: {e}")
    
    if not results:
        print("❌ Нет данных для анализа")
        return
    
    # Создаем QC отчет
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    excel_filename = f"qc_soft_collection_report_{timestamp}.xlsx"
    create_qc_excel_report(results, excel_filename)
    
    # Сводная статистика
    print("\n" + "=" * 50)
    print("📈 СВОДНАЯ СТАТИСТИКА ПО СТАНДАРТАМ QC")
    print("=" * 50)
    
    total_score = sum(r['score'] for r in results)
    avg_score = total_score / len(results)
    
    print(f"📞 Проанализировано звонков: {len(results)}")
    print(f"🎯 Средний балл: {avg_score:.1f}/100")
    
    # Распределение по качеству
    quality_dist = {
        "ОТЛИЧНО": 0,
        "ХОРОШО": 0,
        "УДОВЛЕТВОРИТЕЛЬНО": 0,
        "НЕУДОВЛЕТВОРИТЕЛЬНО": 0
    }
    
    for result in results:
        quality_dist[result['quality']] += 1
    
    print(f"\n📊 РАСПРЕДЕЛЕНИЕ ПО КАЧЕСТВУ:")
    print(f"🏅 Отлично (80-100): {quality_dist['ОТЛИЧНО']} звонков")
    print(f"✅ Хорошо (60-79): {quality_dist['ХОРОШО']} звонков")
    print(f"⚠️ Удовлетворительно (40-59): {quality_dist['УДОВЛЕТВОРИТЕЛЬНО']} звонков")
    print(f"❌ Неудовлетворительно (0-39): {quality_dist['НЕУДОВЛЕТВОРИТЕЛЬНО']} звонков")
    
    # Топ операторов
    print(f"\n🏆 ТОП ОПЕРАТОРОВ ПО СТАНДАРТАМ QC:")
    sorted_results = sorted(results, key=lambda x: x['score'], reverse=True)
    for i, result in enumerate(sorted_results[:3], 1):
        print(f"   {i}. {result['operator']} - {result['score']}/100 - {result['quality']}")
    
    print(f"\n💾 Отчеты сохранены:")
    print(f"   📄 QC Excel отчет: {excel_filename}")

if __name__ == "__main__":
    main()