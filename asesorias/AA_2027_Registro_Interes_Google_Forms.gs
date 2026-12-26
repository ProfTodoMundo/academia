/**
 * Academia Analítica Aplicada — Registro de interés (borrador).
 * En script.google.com, crea un proyecto, pega este código y ejecuta
 * crearRegistroAA2027. Autoriza Forms y Sheets en la cuenta propietaria.
 * Consulta el registro de ejecución para abrir el formulario y la hoja.
 * Revisa los textos, añade el aviso de privacidad y publica manualmente;
 * comprueba el acceso externo antes de compartir el enlace de respuesta.
 * No reutilices el enlace de edición para los estudiantes.
 */
const AA_CONFIG = {
  titulo: 'Academia Analítica Aplicada | Registro de interés 2027',
  responsable: 'Academia Analítica Aplicada · Mtro. Carlos Martínez',
  contacto: 'WhatsApp 442 321 0333',
  avisoPrivacidadURL: '' // Completar con el enlace al aviso revisado antes de publicar.
};

function crearRegistroAA2027() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const props = PropertiesService.getScriptProperties();
    const previo = props.getProperty('AA_FORM_ID');
    if (previo) {
      const existente = FormApp.openById(previo);
      console.log('Ya existe un formulario de este proyecto. No se creará otro.');
      mostrarEnlacesAA_(existente);
      if (props.getProperty('AA_LISTO') !== 'SI') {
        console.log('La creación anterior puede estar incompleta. Revisa y termina el formulario antes de publicar.');
      }
      return;
    }

    const form = FormApp.create(AA_CONFIG.titulo, false);
    props.setProperty('AA_FORM_ID', form.getId());
    form.setDescription([
      'Cuéntanos qué asesoría virtual o curso de admisión te interesa. Te contactaremos para informar disponibilidad, precio y condiciones. El registro es gratuito, no reserva un lugar y no implica un pago.',
      'Este formulario debe ser completado por una persona mayor de edad. Para estudiantes menores de edad, debe responder una madre, padre o tutor. No incluyas datos personales del menor, documentos, domicilio ni información sensible.',
      'Responsable del contacto: ' + AA_CONFIG.responsable + ' · ' + AA_CONFIG.contacto + '.',
      'Las respuestas se utilizarán para atender esta solicitud y dar seguimiento a tu interés educativo.',
      AA_CONFIG.avisoPrivacidadURL
        ? 'Aviso de privacidad: ' + AA_CONFIG.avisoPrivacidadURL
        : 'BORRADOR: insertar aquí el enlace al aviso de privacidad antes de publicar.'
    ].join('\n\n'));
    form.setCollectEmail(false);
    form.setLimitOneResponsePerUser(false);
    form.setPublishingSummary(false);
    form.setAllowResponseEdits(false);
    form.setShowLinkToRespondAgain(false);
    form.setShuffleQuestions(false);
    form.setConfirmationMessage('Gracias por tu interés en Academia Analítica Aplicada. Te contactaremos para confirmar las opciones disponibles. Este registro no es una inscripción ni un compromiso de pago.');

    form.addSectionHeaderItem().setTitle('Datos de contacto de una persona adulta');
    form.addTextItem().setTitle('Nombre de la persona de contacto (mayor de edad)').setRequired(true);
    form.addMultipleChoiceItem().setTitle('¿Quién solicita la información?')
      .setChoiceValues(['Estudiante mayor de edad','Madre, padre o tutor de estudiante menor de edad','Otra persona adulta autorizada']).setRequired(true);
    form.addTextItem().setTitle('Teléfono de WhatsApp de la persona adulta')
      .setHelpText('Escribe diez dígitos en México, o incluye código de país si corresponde. Sin espacios ni guiones.')
      .setValidation(FormApp.createTextValidation().requireTextMatchesPattern('^\\+?[0-9]{10,15}$').setHelpText('Escribe entre 10 y 15 dígitos, con + opcional.').build())
      .setRequired(true);
    form.addTextItem().setTitle('Correo electrónico de contacto (opcional)')
      .setValidation(FormApp.createTextValidation().requireTextIsEmail().build()).setRequired(false);

    form.addSectionHeaderItem().setTitle('Necesidad académica');
    form.addMultipleChoiceItem().setTitle('¿Qué programa te interesa?')
      .setChoiceValues([
        'Regularización · Secundaria',
        'Regularización · Media superior (bachillerato)',
        'Regularización · Educación superior (universidad)',
        'Preparación para ingreso a secundaria',
        'Preparación para ingreso a media superior',
        'Preparación para ingreso a educación superior',
        'Quisiera orientación para elegir'
      ]).setRequired(true);
    form.addCheckboxItem().setTitle('Materias o temas que deseas reforzar')
      .setChoiceValues(['Aritmética y fracciones','Álgebra','Geometría y trigonometría','Precálculo','Cálculo diferencial e integral','Álgebra lineal','Probabilidad y estadística','Métodos numéricos','Razonamiento matemático','Otro o aún no lo sé']).setRequired(true);
    form.addMultipleChoiceItem().setTitle('¿Qué formato prefieres?')
      .setChoiceValues(['Asesoría individual en línea','Grupo reducido de regularización en línea','Curso de preparación para ingreso en línea','No lo sé aún']).setRequired(true);
    form.addMultipleChoiceItem().setTitle('¿Cuándo te gustaría iniciar?')
      .setChoiceValues(['Lo antes posible','En enero de 2027','En febrero de 2027','Más adelante','Solo solicito información']).setRequired(true);
    form.addCheckboxItem().setTitle('Disponibilidad de horario (hora del centro de México)')
      .setChoiceValues(['Entre semana por la mañana','Entre semana por la tarde','Entre semana por la noche','Sábado','Domingo','Horario flexible']).setRequired(true);

    form.addSectionHeaderItem().setTitle('Seguimiento');
    form.addMultipleChoiceItem().setTitle('¿Cómo nos encontraste?')
      .setChoiceValues(['Facebook','Instagram','TikTok','WhatsApp','Google / búsqueda web','Página de Analítica Aplicada','Recomendación','Otro']).setRequired(true);
    form.addParagraphTextItem().setTitle('Comentarios académicos (opcional)')
      .setHelpText('Solo describe qué necesitas aprender. No compartas datos sensibles, documentos ni información personal del menor.')
      .setRequired(false);
    form.addCheckboxItem().setTitle('Autorización para atender mi solicitud')
      .setChoiceValues(['Soy mayor de edad y autorizo que Academia Analítica Aplicada me contacte para atender esta solicitud de información.']).setRequired(true);

    const hoja = SpreadsheetApp.create('AA 2027 · Registro de interesados en asesorías virtuales');
    props.setProperty('AA_SHEET_ID', hoja.getId());
    hoja.setSpreadsheetTimeZone('America/Mexico_City');
    form.setDestination(FormApp.DestinationType.SPREADSHEET, hoja.getId());
    props.setProperty('AA_LISTO', 'SI');

    console.log('BORRADOR CREADO. No está publicado.');
    mostrarEnlacesAA_(form);
    console.log('Antes de publicar: comprueba aviso de privacidad, acceso de personas externas y restricciones de la cuenta. Conserva la hoja privada.');
  } finally {
    lock.releaseLock();
  }
}

function mostrarEnlacesAA_(form) {
  console.log('Editar formulario (privado): ' + form.getEditUrl());
  console.log('Enlace para responder (funcionará tras publicación y configuración de acceso): ' + form.getPublishedUrl());
  const destino = form.getDestinationId();
  if (destino) console.log('Hoja privada de respuestas: https://docs.google.com/spreadsheets/d/' + destino + '/edit');
}
