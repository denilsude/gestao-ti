<?php
require_once('includes/load.php');

$req_fields = array('username','password' );
validate_fields($req_fields);
$username = remove_junk($_POST['username'] ?? null);
$password = remove_junk($_POST['password'] ?? null);

if(empty($errors)){
  $user_id = authenticate($username, $password);
  if($user_id){
    //create session with id
    $session->login($user_id);
    //Update Sign in time
    updateLastLogIn($user_id);
    redirect('dashboard.php',false);

  } else {
    $session->msg("d", "Desculpe, Usuário/Senha incorretos.");
    redirect('index.php',false);
  }

} else {
  $session->msg("d", $errors);
  redirect('index.php',false);
}

?>
